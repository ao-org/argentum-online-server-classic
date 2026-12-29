Attribute VB_Name = "ModRetos"
' Argentum 20 Game Server
'
'    Copyright (C) 2023-2026 Noland Studios LTD
'
'    This program is free software: you can redistribute it and/or modify
'    it under the terms of the GNU Affero General Public License as published by
'    the Free Software Foundation, either version 3 of the License, or
'    (at your option) any later version.
'
'    This program is distributed in the hope that it will be useful,
'    but WITHOUT ANY WARRANTY; without even the implied warranty of
'    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'    GNU Affero General Public License for more details.
'
'    You should have received a copy of the GNU Affero General Public License
'    along with this program.  If not, see <https://www.gnu.org/licenses/>.
'
'    This program was based on Argentum Online 0.11.6
'    Copyright (C) 2002 Márquez Pablo Ignacio
'
'    Argentum Online is based on Baronsoft's VB6 Online RPG
'    You can contact the original creator of ORE at aaron@baronsoft.com
'    for more information about ORE please visit http://www.baronsoft.com/
'
'
'
Option Explicit

Private Const APUESTA_MAXIMA_DEFAULT    As Long = 1000000
Public Const NIVEL_MINIMO_ELO          As Byte = 35
Private Const FACTOR_ELO                As Single = 0.1
Private Const BLOOD_DUEL_ELO_K          As Double = 24
Private Const BLOOD_DUEL_ELO_SCALE      As Double = 400
Private Const BLOOD_DUEL_MAX_ELO_DIFF   As Long = 200
Private Const RONDAS_MAXIMAS            As Byte = 3
Private Const VICTORIAS_PARA_GANAR      As Integer = 2
Private Const PUNTAJE_ABANDONO          As Integer = 123
Private Const NPC_BANQUERO_RETO         As Integer = 3
Private Const TIEMPO_DEPOSITO_ITEMS     As Integer = 60
Private Const TIEMPO_DEPOSITO_ITEMS_DBG As Integer = 20
Private Const SIN_CUENTA_REGRESIVA      As Integer = -1

Private Const CHALLENGE_REQUEST_TIMEOUT_SECONDS As Long = 120
Private Const CHALLENGE_QUEUE_TIMEOUT_SECONDS   As Long = 300
Private Const BLOOD_DUEL_ROUNDS                 As Byte = 1
Private Const COIN_SIDES_MAX                    As Byte = 1
Public Const TOURNAMENT_DAT_FILE                As String = "Torneos.dat"
Private Const TOURNAMENT_NO_POTION_LIMIT        As Integer = -1

Public Retos            As t_Retos
' Clave: índice del oferente. Valor: su nombre, para validar que el slot siga siendo suyo al salir de la cola
Private ListaDeEspera   As New Dictionary
' Clave: índice del oferente. Valor: su nombre. Solicitudes enviadas o en cola, para los vencimientos
Private PendingRequests As New Dictionary

Private Const BLOOD_DUEL_SLOT_COUNT        As Byte = 2
Private Const BLOOD_DUEL_WAIT_SECONDS_DEFAULT As Long = 5
Private Const MILLISECONDS_PER_SECOND      As Long = 1000
Private Const BLOOD_DUEL_NO_POTION_LIMIT   As Integer = -1
Private Const TICK_COUNT_MASK              As Long = &H7FFFFFFF
Private Const CHALLENGE_COUNTDOWN_DEFAULT  As Byte = 5
Private Const BLOOD_DUEL_COUNTDOWN_DEFAULT As Byte = 3
Private Const TOURNAMENT_COUNTDOWN_DEFAULT As Byte = 10
Private Const CHALLENGE_COUNTDOWN_MAX      As Byte = 60

Private Const BLOOD_DUEL_REJECT_GAP_MS     As Long = 2000

Private Type t_BloodDuel
    Map                                As Integer
    SlotX(1 To BLOOD_DUEL_SLOT_COUNT)  As Byte
    SlotY(1 To BLOOD_DUEL_SLOT_COUNT)  As Byte
    winnerPos                          As t_WorldPos
    loserPos                           As t_WorldPos
    Slots(1 To BLOOD_DUEL_SLOT_COUNT)  As t_UserReference
    StartTick                          As Long
    Counting                           As Boolean
    LastJoinedSlot                     As Byte
    RejectedUser(1 To BLOOD_DUEL_SLOT_COUNT) As Integer
    RejectStartTick(1 To BLOOD_DUEL_SLOT_COUNT) As Long
    RejectLastTick(1 To BLOOD_DUEL_SLOT_COUNT)  As Long
End Type

Private BloodDuels()   As t_BloodDuel
Private BloodDuelCount As Integer
Private BloodDuelFee         As Long
Private BloodDuelWaitSeconds As Long

Public Sub CargarInfoRetos()
    On Error GoTo CargarInfoRetos_Err
    Dim File As clsIniManager
    ' Recargar borra el estado de las salas: con un combate en curso, los jugadores quedarían trabados
    If HasChallengeRoomInUse() Then
        Call LogError("ModRetos.CargarInfoRetos: hay combates en curso, no se recargan Retos.dat ni Torneos.dat")
        Exit Sub
    End If
    Set File = New clsIniManager
    Call File.Initialize(DatPath & "Retos.dat")
    With Retos
        .TamañoMaximoEquipo = val(File.GetValue("Retos", "MaximoEquipo"))
        .ApuestaMinima = val(File.GetValue("Retos", "ApuestaMinima"))
        .ApuestaMaxima = val(File.GetValue("Retos", "ApuestaMaxima"))
        If .ApuestaMaxima <= 0 Then .ApuestaMaxima = APUESTA_MAXIMA_DEFAULT
        .TiempoDepositoItems = val(File.GetValue("Retos", "TiempoGuardarItems"))
        If .TiempoDepositoItems <= 0 Then .TiempoDepositoItems = TIEMPO_DEPOSITO_ITEMS
        .ImpuestoApuesta = val(File.GetValue("Retos", "ImpuestoApuesta"))
        .DuracionMaxima = val(File.GetValue("Retos", "DuracionMaxima"))
        .TiempoConteo = ReadCountdownSeconds(File, "TiempoConteo", CHALLENGE_COUNTDOWN_DEFAULT)
        .BloodDuelCountdown = ReadCountdownSeconds(File, "TiempoConteoSangre", BLOOD_DUEL_COUNTDOWN_DEFAULT)
        .TournamentCountdown = ReadCountdownSeconds(File, "TiempoConteoTorneo", TOURNAMENT_COUNTDOWN_DEFAULT)
        .TotalSalas = val(File.GetValue("Salas", "Cantidad"))
        If .TotalSalas <= 0 Then Exit Sub
        ReDim .Salas(1 To .TotalSalas)
        .SalasLibres = .TotalSalas
        .AnchoSala = val(File.GetValue("Salas", "Ancho"))
        .AltoSala = val(File.GetValue("Salas", "Alto"))
        Dim Sala As Integer, SalaStr As String
        For Sala = 1 To .TotalSalas
            SalaStr = "Sala" & Sala
            With .Salas(Sala)
                .PosIzquierda.Map = val(File.GetValue(SalaStr, "Mapa"))
                .PosIzquierda.x = val(File.GetValue(SalaStr, "X"))
                .PosIzquierda.y = val(File.GetValue(SalaStr, "Y"))
                .PosDerecha.Map = .PosIzquierda.Map
                .PosDerecha.x = .PosIzquierda.x + Retos.AnchoSala - 1
                .PosDerecha.y = .PosIzquierda.y + Retos.AltoSala - 1
            End With
        Next
    End With
    Call LoadBloodDuels(File)
    Call LoadTournamentArenas
    Call LoadTournamentConfig
    Set File = Nothing
    Exit Sub
CargarInfoRetos_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CargarInfoRetos", Erl)
End Sub

' Indica si hay alguna sala de reto, duelo de sangre o torneo ocupada
Private Function HasChallengeRoomInUse() As Boolean
    On Error GoTo HasChallengeRoomInUse_Err
    Dim Sala As Integer
    For Sala = 1 To Retos.TotalSalas
        If Retos.Salas(Sala).EnUso Then
            HasChallengeRoomInUse = True
            Exit Function
        End If
    Next
    Exit Function
HasChallengeRoomInUse_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.HasChallengeRoomInUse", Erl)
End Function

' Lee un conteo de [Retos]: si falta o está fuera de rango, usa el valor por defecto
Private Function ReadCountdownSeconds(ByVal iniFile As clsIniManager, ByVal keyName As String, ByVal defaultSeconds As Byte) As Byte
    On Error GoTo ReadCountdownSeconds_Err
    Dim configuredSeconds As Double
    ReadCountdownSeconds = defaultSeconds
    configuredSeconds = val(iniFile.GetValue("Retos", keyName))
    If configuredSeconds < 1 Or configuredSeconds > CHALLENGE_COUNTDOWN_MAX Then Exit Function
    ReadCountdownSeconds = CByte(configuredSeconds)
    Exit Function
ReadCountdownSeconds_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ReadCountdownSeconds", Erl)
End Function

' Segundos de la cuenta regresiva según el origen del reto
Private Function GetCountdownSeconds(ByVal challengeOrigin As e_ChallengeOrigin) As Byte
    On Error GoTo GetCountdownSeconds_Err
    Select Case challengeOrigin
        Case e_ChallengeOrigin.ChallengeOriginBloodDuel
            GetCountdownSeconds = Retos.BloodDuelCountdown
        Case e_ChallengeOrigin.ChallengeOriginTournament
            GetCountdownSeconds = Retos.TournamentCountdown
        Case Else
            GetCountdownSeconds = Retos.TiempoConteo
    End Select
    Exit Function
GetCountdownSeconds_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.GetCountdownSeconds", Erl)
End Function

Private Sub LoadTournamentArenas()
    On Error GoTo LoadTournamentArenas_Err
    Dim File        As clsIniManager
    Dim arenaCount  As Integer
    Dim arenaIndex  As Integer
    Dim baseRooms   As Integer
    Dim Sala        As Integer
    Dim sectionName As String
    ' En el arranque, LoadMainConfigFile llega antes de LoadMapData: sin mapas no se pueden validar las arenas.
    ' La carga real se hace después, desde CargarInfoRetos en General.bas.
    If NumMaps = 0 Then Exit Sub
    Set File = New clsIniManager
    Call File.Initialize(DatPath & TOURNAMENT_DAT_FILE)
    arenaCount = val(File.GetValue("Arenas", "Cantidad"))
    If arenaCount <= 0 Then
        Set File = Nothing
        Exit Sub
    End If
    baseRooms = Retos.TotalSalas
    ReDim Preserve Retos.Salas(1 To baseRooms + arenaCount)
    For arenaIndex = 1 To arenaCount
        sectionName = "Arena" & arenaIndex
        Sala = baseRooms + arenaIndex
        With Retos.Salas(Sala)
            ' Los dos puntos de inicio son los respawns de cada grupo
            .PosIzquierda.Map = val(File.GetValue(sectionName, "Mapa"))
            .PosIzquierda.x = val(File.GetValue(sectionName, "EquipoAX"))
            .PosIzquierda.y = val(File.GetValue(sectionName, "EquipoAY"))
            .PosDerecha.Map = .PosIzquierda.Map
            .PosDerecha.x = val(File.GetValue(sectionName, "EquipoBX"))
            .PosDerecha.y = val(File.GetValue(sectionName, "EquipoBY"))
            .TournamentOnly = True
            .IsMainArena = (val(File.GetValue(sectionName, "Principal")) = 1)
            If Not InMapBounds(.PosIzquierda.Map, .PosIzquierda.x, .PosIzquierda.y) Or Not InMapBounds(.PosDerecha.Map, .PosDerecha.x, .PosDerecha.y) Then
                Call LogError("ModRetos.LoadTournamentArenas: " & sectionName & " tiene posiciones inválidas")
            End If
        End With
    Next
    Retos.TotalSalas = baseRooms + arenaCount
    Set File = Nothing
    Exit Sub
LoadTournamentArenas_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.LoadTournamentArenas", Erl)
End Sub

Public Sub CrearReto(ByVal UserIndex As Integer, ByVal JugadoresStr As String, ByVal Apuesta As Long, ByVal PocionesMaximas As Integer, ByVal CaenItems As Boolean)
    On Error GoTo ErrHandler
    With UserList(UserIndex)
        If .flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.Libre Then
            Call CancelarSolicitudReto(UserIndex, MSG_RETO_CANCELO_SOLICITUD, .name)
        ElseIf IsValidUserRef(.flags.AceptoReto) Then
            Call CancelarSolicitudReto(.flags.AceptoReto.ArrayIndex, MSG_RETO_CANCELO_ADMISION, .name)
        End If
        Dim TamanoReal As Byte: TamanoReal = Retos.TamañoMaximoEquipo * 2 - 1
        If LenB(JugadoresStr) <= 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_RETO_LISTA_INVALIDA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(Retos.TamañoMaximoEquipo)) ' Msg2365=La lista de jugadores no es válida: los equipos deben ser parejos y de hasta ¬1 jugadores.
            Exit Sub
        End If
        Dim Jugadores() As String: Jugadores = Split(JugadoresStr, ";")
        If UBound(Jugadores) > TamanoReal - 1 Or UBound(Jugadores) Mod 2 = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_RETO_LISTA_INVALIDA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(Retos.TamañoMaximoEquipo)) ' Msg2365=La lista de jugadores no es válida: los equipos deben ser parejos y de hasta ¬1 jugadores.
            Exit Sub
        End If
        Dim nombreRepetido As String
        nombreRepetido = NombreRepetidoEnReto(.name, Jugadores)
        If LenB(nombreRepetido) > 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_USUARIO_PUEDE_JUGAR_RETO_MOMENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, nombreRepetido) ' Msg1445=El usuario ¬1 no puede jugar un reto en este momento.
            Exit Sub
        End If
        Dim MaxIndexEquipo As Integer: MaxIndexEquipo = UBound(Jugadores) \ 2
        If Apuesta < Retos.ApuestaMinima Then
            Call WriteLocaleMsg(UserIndex, MSG_APUESTA_MINIMA_MONEDAS_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(Retos.ApuestaMinima)) ' Msg1958=La apuesta mínima es de ¬1 monedas de oro.
            Exit Sub
        End If
        If Apuesta > Retos.ApuestaMaxima Then
            Call WriteLocaleMsg(UserIndex, MSG_APUESTA_MAXIMA_MONEDAS_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(Retos.ApuestaMaxima)) ' Msg2335=La apuesta máxima es de ¬1 monedas de oro.
            Exit Sub
        End If
        If Not CanJoinChallenge(UserIndex, True) Then Exit Sub
        If .Stats.GLD < Apuesta Then
            ' Msg588=No tienes el oro suficiente.
            Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ORO_SUFICIENTE, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If PocionesMaximas >= 0 Then
            If CountHealthPotions(UserIndex) > PocionesMaximas Then
                Call WriteLocaleMsg(UserIndex, MSG_TIENES_DEMASIADAS_POCIONES_ROJAS_CANTIDAD_MAXIMA_1443, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PocionesMaximas) ' Msg1443=Tienes demasiadas pociones rojas (Cantidad máxima: ¬1).
                Exit Sub
            End If
        End If
        With .flags.SolicitudReto
            .Apuesta = Apuesta
            .PocionesMaximas = PocionesMaximas
            .CaenItems = CaenItems
            ReDim .Jugadores(0 To UBound(Jugadores))
            Dim i       As Integer, tIndex As t_UserReference
            Dim Equipo1 As String, Equipo2 As String
            Equipo1 = UserList(UserIndex).name
            For i = 0 To UBound(.Jugadores)
                With .Jugadores(i)
                    If EsGmChar(Jugadores(i)) Then
                        Call WriteLocaleMsg(UserIndex, MSG_PUEDES_JUGAR_RETOS_ADMINISTRADORES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg1444=¡No puedes jugar retos con administradores!
                        Exit Sub
                    End If
                    tIndex = NameIndex(Jugadores(i))
                    If Not IsValidUserRef(tIndex) Then
                        Call WriteLocaleMsg(UserIndex, MSG_NO_USUARIO_PUEDE_JUGAR_RETO_MOMENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, Jugadores(i)) ' Msg1445=El usuario ¬1 no puede jugar un reto en este momento.
                        Exit Sub
                    End If
                    If Not CanJoinChallenge(tIndex.ArrayIndex, False) Then
                        Call WriteLocaleMsg(UserIndex, MSG_NO_USUARIO_PUEDE_JUGAR_RETO_MOMENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(tIndex.ArrayIndex).name) ' Msg1445=El usuario ¬1 no puede jugar un reto en este momento.
                        Exit Sub
                    End If
                    .CurIndex = tIndex
                    .nombre = UserList(.CurIndex.ArrayIndex).name
                    .Aceptado = False
                    If i Mod 2 Then
                        Equipo1 = Equipo1 & IIf((i + 1) \ 2 < MaxIndexEquipo, ", ", " y ") & .nombre
                    Else
                        If LenB(Equipo2) > 0 Then
                            Equipo2 = Equipo2 & IIf(i \ 2 < MaxIndexEquipo, ", ", " y ") & .nombre
                        Else
                            Equipo2 = .nombre
                        End If
                    End If
                End With
            Next
            Dim invitationExtra As String
            Dim detailMessageId As Integer
            Dim detailExtra     As String
            invitationExtra = UserList(UserIndex).name & Chr$(172) & UserList(UserIndex).Stats.ELV
            detailMessageId = IIf(CaenItems, MSG_RETO_DETALLE_CON_ITEMS, MSG_RETO_DETALLE)
            detailExtra = Equipo1 & Chr$(172) & Equipo2 & Chr$(172) & PonerPuntos(Apuesta)
            For i = 0 To UBound(.Jugadores)
                With .Jugadores(i)
                    Call WriteLocaleMsg(.CurIndex.ArrayIndex, MSG_RETO_INVITACION, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, invitationExtra)
                    Call WriteLocaleMsg(.CurIndex.ArrayIndex, detailMessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, detailExtra)
                    If PocionesMaximas >= 0 Then
                        Call WriteLocaleMsg(.CurIndex.ArrayIndex, MSG_RETO_MAXIMO_POCIONES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(PocionesMaximas))
                    End If
                    Call WriteLocaleMsg(.CurIndex.ArrayIndex, MSG_RETO_ESCRIBE_ACEPTAR, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UCase$(UserList(UserIndex).name))
                End With
            Next
            .Estado = e_SolicitudRetoEstado.Enviada
        End With
        Call TrackPendingRequest(UserIndex)
        Call WriteLocaleMsg(UserIndex, MSG_ENVIADO_SOLICITUD_SIGUIENTE_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg1446=Has enviado una solicitud para el siguiente reto:
        Call WriteLocaleMsg(UserIndex, detailMessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, detailExtra)
        If PocionesMaximas >= 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_RETO_MAXIMO_POCIONES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(PocionesMaximas))
        End If
        Call WriteLocaleMsg(UserIndex, MSG_ESCRIBE_CANCELAR_ANULAR_SOLICITUD, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg1447=Escribe /CANCELAR para anular la solicitud.
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CrearReto", Erl)
End Sub

Public Sub AceptarReto(ByVal UserIndex As Integer, ByVal OferenteName As String)
    On Error GoTo ErrHandler
    If Not CanJoinChallenge(UserIndex, True) Then Exit Sub
    If EsGmChar(OferenteName) Then
        Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_JUGAR_RETOS_ADMINISTRADORES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1959=¡No puedes jugar retos con administradores!
        Exit Sub
    End If
    Dim Oferente As t_UserReference
    Oferente = NameIndex(OferenteName)
    If Not IsValidUserRef(Oferente) Then
        Call WriteLocaleMsg(UserIndex, MSG_NO_CONECTADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, OferenteName) ' Msg1960=¬1 no está conectado.
        Exit Sub
    End If
    ' No se puede aceptar el reto propio
    If Oferente.ArrayIndex = UserIndex Then
        Call WriteLocaleMsg(UserIndex, MSG_NO_INVITADO_NINGUN_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(UserIndex).Name) ' Msg1961=¬1 no te ha invitado a ningún reto o ha sido cancelado.
        Exit Sub
    End If
    With UserList(UserIndex)
        ' Si ya había aceptado este mismo reto, solo se le recuerda: no se cancela nada
        If IsValidUserRef(.flags.AceptoReto) Then
            If .flags.AceptoReto.ArrayIndex = Oferente.ArrayIndex Then
                Call WriteLocaleMsg(UserIndex, MSG_HAS_ACEPTADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(Oferente.ArrayIndex).Name) ' Msg1964=Has aceptado el reto de ¬1.
                Exit Sub
            End If
        End If
        If .flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.Libre Then
            Call CancelarSolicitudReto(UserIndex, MSG_RETO_CANCELO_SOLICITUD, .Name)
        ElseIf IsValidUserRef(.flags.AceptoReto) Then
            Call CancelarSolicitudReto(.flags.AceptoReto.ArrayIndex, MSG_RETO_CANCELO_ADMISION, .Name)
        End If
    End With
    With UserList(Oferente.ArrayIndex).flags.SolicitudReto
        Dim JugadorIndex As Integer
        JugadorIndex = IndiceJugadorEnSolicitud(UserIndex, Oferente.ArrayIndex)
        If JugadorIndex < 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_INVITADO_NINGUN_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(Oferente.ArrayIndex).name) ' Msg1961=¬1 no te ha invitado a ningún reto o ha sido cancelado.
            Exit Sub
        End If
        If UserList(UserIndex).Stats.GLD < .Apuesta Then
            Call WriteLocaleMsg(UserIndex, MSG_NECESITAS_MONEDAS_ORO_ACEPTAR_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(.Apuesta)) ' Msg1962=Necesitas al menos ¬1 monedas de oro para aceptar este reto.
            Exit Sub
        End If
        If .PocionesMaximas >= 0 Then
            If CountHealthPotions(UserIndex) > .PocionesMaximas Then
                Call WriteLocaleMsg(UserIndex, MSG_TIENES_DEMASIADAS_POCIONES_ROJAS_CANTIDAD_MAXIMA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, .PocionesMaximas) ' Msg1963=Tienes demasiadas pociones rojas (Cantidad máxima: ¬1).
                Exit Sub
            End If
        End If
        Call MensajeATodosSolicitud(Oferente.ArrayIndex, MSG_RETO_JUGADOR_ACEPTO, UserList(UserIndex).name, e_FontTypeNames.FONTTYPE_INFO)
        .Jugadores(JugadorIndex).Aceptado = True
        Call SetUserRef(.Jugadores(JugadorIndex).CurIndex, UserIndex)
        UserList(UserIndex).flags.AceptoReto = Oferente
        Call WriteLocaleMsg(UserIndex, MSG_HAS_ACEPTADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(Oferente.ArrayIndex).name) ' Msg1964=Has aceptado el reto de ¬1.
        Dim FaltanAceptar As String
        Dim i             As Integer
        For i = 0 To UBound(.Jugadores)
            If Not .Jugadores(i).Aceptado Then
                FaltanAceptar = FaltanAceptar & .Jugadores(i).nombre & " - "
            End If
        Next
        If LenB(FaltanAceptar) > 0 Then
            FaltanAceptar = Left$(FaltanAceptar, Len(FaltanAceptar) - 3)
            Call MensajeATodosSolicitud(Oferente.ArrayIndex, MSG_RETO_FALTAN_ACEPTAR, FaltanAceptar, e_FontTypeNames.FONTTYPE_New_Gris)
            Exit Sub
        End If
        Call MensajeATodosSolicitud(Oferente.ArrayIndex, MSG_RETO_TODOS_ACEPTARON, vbNullString, e_FontTypeNames.FONTTYPE_New_Gris)
        Call BuscarSala(Oferente.ArrayIndex)
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AceptarReto", Erl)
End Sub

Public Sub CancelarSolicitudReto(ByVal Oferente As Integer, ByVal MessageId As Integer, ByVal MessageExtra As String)
    On Error GoTo ErrHandler
    With UserList(Oferente).flags.SolicitudReto
        If .Estado = e_SolicitudRetoEstado.EnCola Then
            If ListaDeEspera.Exists(Oferente) Then
                Call ListaDeEspera.Remove(Oferente)
            End If
        End If
        .Estado = e_SolicitudRetoEstado.Libre
        Dim i As Integer, tUser As t_UserReference
        ' Enviamos a los invitados
        For i = 0 To UBound(.Jugadores)
            tUser = NameIndex(.Jugadores(i).nombre)
            If IsValidUserRef(tUser) Then
                Call WriteLocaleMsg(tUser.ArrayIndex, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, MessageExtra)
                Call WriteLocaleMsg(tUser.ArrayIndex, MSG_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1965=El reto ha sido cancelado.
                If .Jugadores(i).Aceptado Then
                    Call SetUserRef(UserList(tUser.ArrayIndex).flags.AceptoReto, 0)
                End If
            End If
        Next
        ' Y al oferente por separado
        Call WriteLocaleMsg(Oferente, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, MessageExtra)
        Call WriteLocaleMsg(Oferente, MSG_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1965=El reto ha sido cancelado.
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CancelarSolicitudReto", Erl)
End Sub


Private Sub TrackPendingRequest(ByVal Oferente As Integer)
    On Error GoTo TrackPendingRequest_Err
    ' Al enviarse y al entrar a la cola: cada estado tiene su propio plazo desde ese momento
    UserList(Oferente).flags.SolicitudReto.SentTick = GetTickCountRaw() And TICK_COUNT_MASK
    PendingRequests.item(Oferente) = UserList(Oferente).Name
    Exit Sub
TrackPendingRequest_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.TrackPendingRequest", Erl)
End Sub

Public Sub CheckChallengeRequestTimeouts()
    On Error GoTo CheckChallengeRequestTimeouts_Err
    Dim pendingKeys As Variant
    Dim keyIndex    As Long
    Dim Oferente    As Integer
    Dim currentTick As Long
    Dim elapsedMs   As Long
    If PendingRequests.count = 0 Then Exit Sub
    currentTick = GetTickCountRaw() And TICK_COUNT_MASK
    ' Copia de las claves: se pueden quitar entradas mientras se recorre
    pendingKeys = PendingRequests.Keys
    For keyIndex = 0 To UBound(pendingKeys)
        Oferente = pendingKeys(keyIndex)
        If Not IsPendingRequestOwner(Oferente, PendingRequests.item(Oferente)) Then
            ' Ya arrancó, se canceló o el slot es de otro usuario
            Call PendingRequests.Remove(Oferente)
        Else
            With UserList(Oferente).flags.SolicitudReto
                If currentTick < .SentTick Then
                    ' Vuelta del contador de ticks: se reinicia la referencia
                    .SentTick = currentTick
                Else
                    elapsedMs = currentTick - .SentTick
                    If .Estado = e_SolicitudRetoEstado.Enviada And elapsedMs >= CHALLENGE_REQUEST_TIMEOUT_SECONDS * MILLISECONDS_PER_SECOND Then
                        Call PendingRequests.Remove(Oferente)
                        Call CancelarSolicitudReto(Oferente, MSG_RETO_SOLICITUD_VENCIDA, vbNullString) ' Msg2363
                    ElseIf .Estado = e_SolicitudRetoEstado.EnCola And elapsedMs >= CHALLENGE_QUEUE_TIMEOUT_SECONDS * MILLISECONDS_PER_SECOND Then
                        Call PendingRequests.Remove(Oferente)
                        Call CancelarSolicitudReto(Oferente, MSG_RETO_COLA_VENCIDA, vbNullString) ' Msg2364
                    End If
                End If
            End With
        End If
    Next
    Exit Sub
CheckChallengeRequestTimeouts_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CheckChallengeRequestTimeouts", Erl)
End Sub

Private Function IsPendingRequestOwner(ByVal Oferente As Integer, ByVal NombreOferente As String) As Boolean
    On Error GoTo IsPendingRequestOwner_Err
    Dim referencia As t_UserReference
    referencia = NameIndex(NombreOferente)
    If Not IsValidUserRef(referencia) Then Exit Function
    If referencia.ArrayIndex <> Oferente Then Exit Function
    If UserList(Oferente).flags.SolicitudReto.Estado = e_SolicitudRetoEstado.Libre Then Exit Function
    IsPendingRequestOwner = True
    Exit Function
IsPendingRequestOwner_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsPendingRequestOwner", Erl)
End Function

Private Sub BuscarSala(ByVal Oferente As Integer)
    On Error GoTo ErrHandler
    With UserList(Oferente).flags.SolicitudReto
        If Retos.SalasLibres <= 0 Then
            ListaDeEspera.item(Oferente) = UserList(Oferente).name
            .Estado = e_SolicitudRetoEstado.EnCola
            Call TrackPendingRequest(Oferente)
            Call MensajeATodosSolicitud(Oferente, MSG_RETO_SIN_SALAS, vbNullString, e_FontTypeNames.FONTTYPE_FIGHT)
            Exit Sub
        End If
        Dim Sala As Integer, SalaAleatoria As Integer
        SalaAleatoria = RandomNumber(1, Retos.SalasLibres)
        For Sala = 1 To Retos.TotalSalas
            If Not Retos.Salas(Sala).EnUso And Not Retos.Salas(Sala).TournamentOnly Then
                SalaAleatoria = SalaAleatoria - 1
                If SalaAleatoria = 0 Then Exit For
            End If
        Next
        ' Contador desincronizado: no hay ninguna sala libre de verdad, el reto espera en la cola
        If Sala > Retos.TotalSalas Then
            Call LogError("ModRetos.BuscarSala: SalasLibres desincronizado (" & Retos.SalasLibres & ")")
            ListaDeEspera.item(Oferente) = UserList(Oferente).Name
            .Estado = e_SolicitudRetoEstado.EnCola
            Call TrackPendingRequest(Oferente)
            Call MensajeATodosSolicitud(Oferente, MSG_RETO_SIN_SALAS, vbNullString, e_FontTypeNames.FONTTYPE_FIGHT)
            Exit Sub
        End If
        Call IniciarReto(Oferente, Sala)
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.BuscarSala", Erl)
End Sub

Private Sub IniciarReto(ByVal Oferente As Integer, ByVal Sala As Integer)
    On Error GoTo ErrHandler
    Dim challengePlayers() As t_UserReference
    Dim challengeRules     As t_ChallengeRules
    Dim playerSlot         As Integer
    Dim invitedIndex       As Integer
    Dim coinSide           As Byte
    ' Última comprobación de si todos pueden entrar/pagar
    If Not TodosPuedenReto(Oferente) Then Exit Sub
    challengeRules = BuildNormalChallengeRules(Oferente)
    With UserList(Oferente).flags.SolicitudReto
        ReDim challengePlayers(0 To UBound(.Jugadores) + 1)
        ' Moneda 50-50: el oferente va al inicio (izquierda) o al final (derecha)
        coinSide = RandomNumber(0, COIN_SIDES_MAX)
        If coinSide = 0 Then
            Call SetUserRef(challengePlayers(playerSlot), Oferente)
            playerSlot = playerSlot + 1
        End If
        ' Índices pares = equipo izquierdo, impares = equipo derecho
        For invitedIndex = 0 To UBound(.Jugadores)
            challengePlayers(playerSlot) = .Jugadores(invitedIndex).CurIndex
            playerSlot = playerSlot + 1
            Call SetUserRef(UserList(.Jugadores(invitedIndex).CurIndex.ArrayIndex).flags.AceptoReto, 0)
        Next
        If coinSide = COIN_SIDES_MAX Then
            Call SetUserRef(challengePlayers(playerSlot), Oferente)
        End If
        .Estado = e_SolicitudRetoEstado.Libre
    End With
    Call StartChallengeFight(Sala, challengePlayers, challengeRules, e_ChallengeOrigin.ChallengeOriginNormal, 0)
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IniciarReto", Erl)
End Sub

Private Sub StartChallengeFight(ByVal Sala As Integer, ByRef Players() As t_UserReference, ByRef Rules As t_ChallengeRules, ByVal Origin As e_ChallengeOrigin, ByVal OriginIndex As Integer)
    On Error GoTo StartChallengeFight_Err
    Dim indiceJugador As Integer
    Dim playerIndex   As Integer
    Dim playerTeam    As e_EquipoReto
    Dim betStr        As String
    betStr = PonerPuntos(Rules.Bet)
    With Retos.Salas(Sala)
        .Origin = Origin
        .OriginIndex = OriginIndex
        .Rules = Rules
        .EnUso = True
        .Fase = e_FaseReto.EnJuego
        .TiempoItems = 0
        .Puntaje = 0
        .Ronda = 1
        .RoundsPlayed = 0
        .LastRoundWinner = e_EquipoReto.Izquierda
        .HeldItemCount = 0
        Erase .HeldItems
        Erase .HeldItemTeams
        .TiempoRestante = Retos.DuracionMaxima
        .Jugadores = Players
        ' Índices pares = izquierda, impares = derecha
        .TamañoEquipoIzq = (UBound(.Jugadores) \ 2) + 1
        .TamañoEquipoDer = (UBound(.Jugadores) + 1) \ 2
        For indiceJugador = 0 To UBound(.Jugadores)
            playerIndex = .Jugadores(indiceJugador).ArrayIndex
            If indiceJugador Mod 2 = 0 Then
                playerTeam = e_EquipoReto.Izquierda
            Else
                playerTeam = e_EquipoReto.Derecha
            End If
            Call PreparePlayerForChallenge(playerIndex, Sala, playerTeam)
            If Rules.Bet > 0 Then
                UserList(playerIndex).Stats.GLD = UserList(playerIndex).Stats.GLD - Rules.Bet
                Call WriteUpdateGold(playerIndex)
                Call WriteLocaleMsg(playerIndex, MSG_OTORGAS_MONEDAS_ORO_POZO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, betStr) ' Msg1966=Otorgas ¬1 monedas de oro al pozo del reto.
            End If
            If Origin = e_ChallengeOrigin.ChallengeOriginTournament Then
                Call WriteLocaleMsg(PlayerIndex, MSG_TOURNAMENT_YOUR_FIGHT_STARTS, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(Rules.MaxRounds)) ' Msg2413=¡Comienza tu combate! Al mejor de ¬1.
            Else
                Call WriteLocaleMsg(PlayerIndex, MSG_COMENZADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1967=¡Ha comenzado el reto!
            End If
            If Origin = e_ChallengeOrigin.ChallengeOriginNormal Then
                Call WriteLocaleMsg(playerIndex, MSG_ADMITIR_DERROTA_ESCRIBE_ABANDONAR, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1968=Para admitir la derrota escribe /ABANDONAR.
            End If
        Next
    End With
    If Not Retos.Salas(Sala).TournamentOnly Then
        Retos.SalasLibres = Retos.SalasLibres - 1
    End If
    Call iniciarRonda(Sala)
    Exit Sub
StartChallengeFight_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.StartChallengeFight", Erl)
End Sub

Private Sub PreparePlayerForChallenge(ByVal UserIndex As Integer, ByVal Sala As Integer, ByVal Equipo As e_EquipoReto)
    On Error GoTo PreparePlayerForChallenge_Err
    With UserList(UserIndex)
        ' Si tenía otra solicitud pendiente (propia o aceptada), se cancela
        If .flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.Libre Then
            Call CancelarSolicitudReto(UserIndex, MSG_RETO_CANCELO_SOLICITUD, .Name)
        ElseIf IsValidUserRef(.flags.AceptoReto) Then
            Call CancelarSolicitudReto(.flags.AceptoReto.ArrayIndex, MSG_RETO_CANCELO_ADMISION, .Name)
        End If
        If .flags.Montado <> 0 Then
            Call DoMontar(UserIndex, ObjData(.invent.EquippedSaddleObjIndex), .invent.EquippedSaddleSlot, True)
        End If
        If .flags.Nadando <> 0 Or .flags.Navegando <> 0 Then
            Call DoNavega(UserIndex, ObjData(.invent.EquippedShipObjIndex), .invent.EquippedShipSlot)
        End If
        ' Una runa o /HOGAR en curso no puede completarse dentro de la arena
        If .Counters.TimerBarra > 0 Then
            Call CancelPendingAction(UserIndex)
        End If
        .flags.EnReto = True
        .flags.EquipoReto = Equipo
        .flags.SalaReto = Sala
        .flags.LastPos = .pos
        .flags.ChallengeDamageDealt = 0
    End With
    Exit Sub
PreparePlayerForChallenge_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.PreparePlayerForChallenge", Erl)
End Sub

Private Function BuildNormalChallengeRules(ByVal Oferente As Integer) As t_ChallengeRules
    On Error GoTo BuildNormalChallengeRules_Err
    With UserList(Oferente).flags.SolicitudReto
        BuildNormalChallengeRules.Bet = .Apuesta
        BuildNormalChallengeRules.MaxPotions = .PocionesMaximas
        BuildNormalChallengeRules.DropItems = .CaenItems
        ' Un reto por items no puede terminar empatado
        BuildNormalChallengeRules.AllowsDraw = Not .CaenItems
    End With
    BuildNormalChallengeRules.MaxRounds = RONDAS_MAXIMAS
    BuildNormalChallengeRules.WinsToWin = VICTORIAS_PARA_GANAR
    BuildNormalChallengeRules.AppliesElo = False
    BuildNormalChallengeRules.AnnounceResult = True
    BuildNormalChallengeRules.KeepsConsumables = False
    Exit Function
BuildNormalChallengeRules_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.BuildNormalChallengeRules", Erl)
End Function

Private Sub iniciarRonda(ByVal Sala As Integer)
    On Error GoTo iniciarRonda_Err
    Dim indiceJugador As Integer
    Dim tUser         As t_UserReference
    Dim countdownSeconds As Byte
    ' Los lados se intercambian en cada ronda: el rival puede seguir parado en el punto de inicio
    Call ClearChallengeStartTiles(Sala)
    With Retos.Salas(Sala)
        countdownSeconds = GetCountdownSeconds(.Origin)
        ' En el torneo el tiempo máximo es por ronda, no por combate
        If .Origin = e_ChallengeOrigin.ChallengeOriginTournament Then
            .tiempoRestante = Retos.DuracionMaxima
        End If
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If IsValidUserRef(tUser) Then
                Call RevivirYLimpiar(tUser.ArrayIndex)
                If .Origin = e_ChallengeOrigin.ChallengeOriginTournament Then
                    Call RestorePlayerVitals(tUser.ArrayIndex)
                    ' El desempate por tiempo se decide con el daño de cada ronda
                    UserList(tUser.ArrayIndex).flags.ChallengeDamageDealt = 0
                End If
                ' Usando el número de ronda y el índice, decidimos el lado al que corresponde
                If (.Ronda + indiceJugador) Mod 2 = 1 Then
                    Call WarpToLegalPos(tUser.ArrayIndex, .PosIzquierda.Map, .PosIzquierda.x, .PosIzquierda.y, True)
                Else
                    Call WarpToLegalPos(tUser.ArrayIndex, .PosDerecha.Map, .PosDerecha.x, .PosDerecha.y, True)
                End If
                If countdownSeconds > 0 Then
                    UserList(tUser.ArrayIndex).Counters.CuentaRegresiva = countdownSeconds
                    Call WriteStopped(tUser.ArrayIndex, True)
                End If
                ' En el torneo, la primera ronda ya se anuncia con MSG_TOURNAMENT_YOUR_FIGHT_STARTS
                If .Origin <> e_ChallengeOrigin.ChallengeOriginTournament Or .Ronda > 1 Then
                    Call WriteLocaleMsg(tUser.ArrayIndex, MSG_COMIENZA_RONDA_N, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, .Ronda) ' Msg1969=Comienza la ronda ¬1.
                End If
            End If
        Next
    End With
    Exit Sub
iniciarRonda_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.iniciarRonda", Erl)
End Sub

' Corre a una casilla vecina a los jugadores de la sala parados en un punto de inicio
Private Sub ClearChallengeStartTiles(ByVal Sala As Integer)
    On Error GoTo ClearChallengeStartTiles_Err
    Dim playerSlot   As Integer
    Dim PlayerIndex  As Integer
    Dim playerPos    As t_WorldPos
    Dim isOnLeftPos  As Boolean
    Dim isOnRightPos As Boolean
    With Retos.Salas(Sala)
        For playerSlot = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(playerSlot)) Then
                PlayerIndex = .Jugadores(playerSlot).ArrayIndex
                playerPos = UserList(PlayerIndex).pos
                isOnLeftPos = (playerPos.Map = .PosIzquierda.Map And playerPos.x = .PosIzquierda.x And playerPos.y = .PosIzquierda.y)
                isOnRightPos = (playerPos.Map = .PosDerecha.Map And playerPos.x = .PosDerecha.x And playerPos.y = .PosDerecha.y)
                If isOnLeftPos Or isOnRightPos Then
                    ' Su propia casilla cuenta como ocupada, así que WarpToLegalPos lo deja en una vecina
                    Call WarpToLegalPos(PlayerIndex, playerPos.Map, playerPos.x, playerPos.y, False)
                End If
            End If
        Next
    End With
    Exit Sub
ClearChallengeStartTiles_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ClearChallengeStartTiles", Erl)
End Sub

Public Sub MuereEnReto(ByVal UserIndex As Integer)
    On Error GoTo MuereEnReto_Err
    Dim Sala   As Integer
    Dim Equipo As e_EquipoReto
    Sala = UserList(UserIndex).flags.SalaReto
    Equipo = UserList(UserIndex).flags.EquipoReto
    If Sala <= 0 Then Exit Sub
    ' Solo cuentan las muertes con la pelea en curso: en la fase de items el reto ya está pagado
    If Retos.Salas(Sala).Fase <> e_FaseReto.EnJuego Then Exit Sub
    If EquipoTieneVivos(Sala, Equipo) Then Exit Sub
    ' Están todos muertos, ganó el equipo contrario
    Call ProcesarRondaGanada(Sala, EquipoContrario(Equipo))
    Exit Sub
MuereEnReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.MuereEnReto", Erl)
End Sub

Private Sub ProcesarRondaGanada(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto)
    On Error GoTo ProcesarRondaGanada_Err
    Dim indiceJugador As Integer
    Dim leftNames     As String
    Dim rightNames    As String
    Dim winnerNames   As String
    Dim leftWins      As Integer
    Dim rightWins     As Integer
    Dim scoreText     As String
    With Retos.Salas(Sala)
        If Equipo = e_EquipoReto.Derecha Then
            .Puntaje = .Puntaje + 1
        Else
            .Puntaje = .Puntaje - 1
        End If
        ' Para el desempate por tiempo: quién ganó la última ronda completa
        .LastRoundWinner = Equipo
        .RoundsPlayed = .RoundsPlayed + 1
        ' Puntaje = victorias de la derecha menos victorias de la izquierda
        leftWins = (.RoundsPlayed - .Puntaje) \ 2
        rightWins = (.RoundsPlayed + .Puntaje) \ 2
        ' Si terminó la última ronda o algún equipo ya tiene las victorias necesarias
        If .Ronda >= .Rules.MaxRounds Or leftWins >= .Rules.WinsToWin Or rightWins >= .Rules.WinsToWin Then
            Call FinalizarReto(Sala, False)
            Exit Sub
        End If
        .Ronda = .Ronda + 1
        leftNames = ArmarNombresEquipo(Sala, e_EquipoReto.Izquierda)
        rightNames = ArmarNombresEquipo(Sala, e_EquipoReto.Derecha)
        If Equipo = e_EquipoReto.Izquierda Then
            winnerNames = leftNames
        Else
            winnerNames = rightNames
        End If
        scoreText = winnerNames
        For indiceJugador = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                Call WriteLocaleMsg(.Jugadores(indiceJugador).ArrayIndex, MSG_CHALLENGE_ROUND_SCORE, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, scoreText) ' Msg2414=Ronda para ¬1. Marcador: ¬2 ¬3 - ¬4 ¬5.
            End If
        Next
    End With
    Call iniciarRonda(Sala)
    Exit Sub
ProcesarRondaGanada_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ProcesarRondaGanada", Erl)
End Sub

' Tiempo agotado: en el torneo define la ronda por daño; en el resto termina el reto
Public Sub HandleChallengeTimeout(ByVal Sala As Integer)
    On Error GoTo HandleChallengeTimeout_Err
    Dim leftDamage    As Long
    Dim rightDamage   As Long
    Dim winnerDamage  As Long
    Dim loserDamage   As Long
    Dim winnerTeam    As e_EquipoReto
    Dim messageExtra  As String
    Dim indiceJugador As Integer
    If Retos.Salas(Sala).Origin <> e_ChallengeOrigin.ChallengeOriginTournament Then
        Call FinalizarReto(Sala, True)
        Exit Sub
    End If
    leftDamage = GetTeamDamage(Sala, e_EquipoReto.Izquierda)
    rightDamage = GetTeamDamage(Sala, e_EquipoReto.Derecha)
    ' Mismo daño: termina el combate con las reglas de desempate de siempre
    If leftDamage = rightDamage Then
        Call FinalizarReto(Sala, True)
        Exit Sub
    End If
    If leftDamage > rightDamage Then
        winnerTeam = e_EquipoReto.Izquierda
        winnerDamage = leftDamage
        loserDamage = rightDamage
    Else
        winnerTeam = e_EquipoReto.Derecha
        winnerDamage = rightDamage
        loserDamage = leftDamage
    End If
    messageExtra = ArmarNombresEquipo(Sala, winnerTeam) & Chr$(172) & PonerPuntos(winnerDamage) & Chr$(172) & PonerPuntos(loserDamage)
    With Retos.Salas(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                Call WriteLocaleMsg(.Jugadores(indiceJugador).ArrayIndex, MSG_RETO_DESEMPATE_DANIO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, messageExtra)
            End If
        Next
    End With
    Call ProcesarRondaGanada(Sala, winnerTeam)
    Exit Sub
HandleChallengeTimeout_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.HandleChallengeTimeout", Erl)
End Sub

Public Sub FinalizarReto(ByVal Sala As Integer, ByVal TiempoAgotado As Boolean)
    On Error GoTo FinalizarReto_Err
    Dim indiceJugador        As Integer
    Dim tUser                As t_UserReference
    Dim oroTotal             As Long
    Dim oroPorJugador        As Long
    Dim oroStr               As String
    Dim nombresIzquierda     As String
    Dim nombresDerecha       As String
    Dim eloTotalIzquierda    As Long
    Dim eloTotalDerecha      As Long
    Dim winsIzquierda        As Long
    Dim winsDerecha          As Long
    Dim eloDiff              As Long
    Dim todosAptos           As Boolean
    Dim liberarSala          As Boolean
    Dim ganador              As e_EquipoReto
    Dim equipoGanador        As String
    Dim equipoPerdedor       As String
    Dim isTournamentFight    As Boolean
    Dim tournamentFightIndex As Integer
    Dim tournamentIsDraw     As Boolean
    
    ' Un reto se finaliza una sola vez: evita pagar el pozo de nuevo
    If Retos.Salas(Sala).Fase <> e_FaseReto.EnJuego Then Exit Sub
    ' Sin empate permitido, el tiempo agotado con el marcador parejo se desempata
    If TiempoAgotado And Retos.Salas(Sala).Puntaje = 0 And Not Retos.Salas(Sala).Rules.AllowsDraw Then
        Call ResolveTimeoutTiebreak(Sala)
    End If
    If Retos.Salas(Sala).Origin = e_ChallengeOrigin.ChallengeOriginBloodDuel Then
        Call FinishBloodDuel(Sala)
        Exit Sub
    End If
    With Retos.Salas(Sala)
        .Fase = e_FaseReto.Finalizando
        isTournamentFight = (.Origin = e_ChallengeOrigin.ChallengeOriginTournament)
        tournamentFightIndex = .OriginIndex
        ' El desempate por tiempo ya corrió: puntaje 0 = nada los separó
        tournamentIsDraw = (.Puntaje = 0)
        ' Calculamos el oro total del premio, descontando el impuesto
        oroTotal = .Rules.Bet * (UBound(.Jugadores) + 1)
        OroTotal = OroTotal * (1 - Retos.ImpuestoApuesta)
        todosAptos = True
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If IsValidUserRef(tUser) Then
                todosAptos = todosAptos And (UserList(tUser.ArrayIndex).Stats.ELV >= NIVEL_MINIMO_ELO)
                If indiceJugador Mod 2 = 0 Then
                    eloTotalIzquierda = eloTotalIzquierda + UserList(tUser.ArrayIndex).Stats.ELO
                Else
                    eloTotalDerecha = eloTotalDerecha + UserList(tUser.ArrayIndex).Stats.ELO
                End If
            End If
        Next
        nombresIzquierda = ArmarNombresEquipo(Sala, e_EquipoReto.Izquierda)
        nombresDerecha = ArmarNombresEquipo(Sala, e_EquipoReto.Derecha)
        If .Puntaje = 0 Then
            ' Empate: cada uno de los que siguen en la sala recupera su apuesta completa, sin impuesto.
            ' Quien abandonó pierde lo que apostó.
            oroPorJugador = .Rules.Bet
            oroStr = PonerPuntos(oroPorJugador)
            For indiceJugador = 0 To UBound(.Jugadores)
                tUser = .Jugadores(indiceJugador)
                If IsValidUserRef(tUser) Then
                    If oroPorJugador > 0 Then
                        UserList(tUser.ArrayIndex).Stats.GLD = UserList(tUser.ArrayIndex).Stats.GLD + oroPorJugador
                        Call WriteUpdateGold(tUser.ArrayIndex)
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HAS_GANADO_MONEDAS_DE_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, oroStr) ' Has ganado X monedas de oro
                    End If
                    If TiempoAgotado Then
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_AGOTADO_TIEMPO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1971=Se ha agotado el tiempo del reto.
                    End If
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    Call SacarDeReto(tUser.ArrayIndex)
                    Call DevolverPosAnterior(tUser.ArrayIndex)
                End If
            Next
            If .Rules.AnnounceResult Then
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_VS_NINGUNO_PUDO_VENCER_RIVAL, nombresIzquierda & "¬" & nombresDerecha, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1670=Retos » ¬1 vs ¬2. Ninguno pudo vencer a su rival.
            End If
            ' Los jugadores ya volvieron a la ciudad: si no les entra en el inventario, cae a sus pies
            Call DeliverHeldItemsOnDraw(Sala)
            liberarSala = True
        Else
            ganador = ObtenerGanador(Sala)
            If ganador = e_EquipoReto.Izquierda Then
                winsIzquierda = .TamañoEquipoDer
                winsDerecha = -.TamañoEquipoIzq
            Else
                winsIzquierda = -.TamañoEquipoDer
                winsDerecha = .TamañoEquipoIzq
            End If
            ' Pagamos a los ganadores que no abandonaron
            oroPorJugador = oroTotal \ ObtenerTamañoEquipo(Sala, ganador)
            oroStr = PonerPuntos(oroPorJugador)
            For indiceJugador = 0 To UBound(.Jugadores)
                tUser = .Jugadores(indiceJugador)
                If IsValidUserRef(tUser) Then
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    If TiempoAgotado Then
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_AGOTADO_TIEMPO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1971=Se ha agotado el tiempo del reto.
                    End If
                    If UserList(tUser.ArrayIndex).flags.EquipoReto = Ganador Then
                        If oroPorJugador > 0 Then
                            UserList(tUser.ArrayIndex).Stats.GLD = UserList(tUser.ArrayIndex).Stats.GLD + oroPorJugador
                            Call WriteUpdateGold(tUser.ArrayIndex)
                            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HAS_GANADO_MONEDAS_DE_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, oroStr) ' Has ganado X monedas de oro
                        End If
                        If .Rules.DropItems Then
                            ' Se queda en la sala para levantar los items
                            UserList(tUser.ArrayIndex).Counters.CuentaRegresiva = SIN_CUENTA_REGRESIVA
                            Call WarpToLegalPos(tUser.ArrayIndex, .PosIzquierda.Map, .PosIzquierda.x, .PosIzquierda.y, True)
                        Else
                            ' El ganador espera su próximo combate con las barras llenas
                            If isTournamentFight Then
                                Call RestorePlayerVitals(tUser.ArrayIndex)
                            End If
                            Call SacarDeReto(tUser.ArrayIndex)
                            Call DevolverPosAnterior(tUser.ArrayIndex)
                        End If
                    Else
                        If .Rules.DropItems Then
                            Call TirarItemsEnPos(tUser.ArrayIndex, ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x, ((.PosDerecha.y - .PosIzquierda.y) \ 2) + .PosIzquierda.y)
                        End If
                        Call SacarDeReto(tUser.ArrayIndex)
                        Call DevolverPosAnterior(tUser.ArrayIndex)
                    End If
                End If
            Next
            If .Rules.AnnounceResult Then
                equipoGanador = IIf(ganador = e_EquipoReto.Izquierda, nombresIzquierda, nombresDerecha)
                equipoPerdedor = IIf(ganador = e_EquipoReto.Izquierda, nombresDerecha, nombresIzquierda)
                If UBound(.Jugadores) > 1 Then
                    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_EQUIPO_VENCIO_EQUIPO_QUEDO_BOTIN_MONEDAS, equipoGanador & "¬" & equipoPerdedor & "¬" & PonerPuntos(.Rules.Bet), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1671=Retos » El equipo ¬1 venció al equipo ¬2 y se quedó con el botín de: ¬3 monedas de oro.
                Else ' 1 vs 1
                    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_VENCIO_QUEDO_BOTIN_MONEDAS_ORO, equipoGanador & "¬" & equipoPerdedor & "¬" & PonerPuntos(.Rules.Bet), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1672=Retos » ¬1 venció a ¬2 y se quedó con el botín de: ¬3 monedas de oro.
                End If
            End If
            If .Rules.DropItems Then
                Call IniciarDepositoItems(Sala)
            Else
                liberarSala = True
            End If
        End If
        ' ELO solo si las reglas lo aplican y hubo ganador (en empate no se mueve)
        ' Actualizamos el ELO de cada jugador, inspirados en `Algoritmo de 400`
        ' https://en.wikipedia.org/wiki/Elo_rating_system
        If .Rules.AppliesElo And .Puntaje <> 0 Then
            For indiceJugador = 0 To UBound(.Jugadores)
                tUser = .Jugadores(indiceJugador)
                If IsValidUserRef(tUser) Then
                    If todosAptos Then
                        If indiceJugador Mod 2 = 0 Then ' Jugadores en el equipo izquierdo
                            eloDiff = winsIzquierda * (eloTotalDerecha * FACTOR_ELO)
                        Else
                            eloDiff = winsDerecha * (eloTotalIzquierda * FACTOR_ELO)
                        End If
                        If eloDiff > 0 Then
                            Call SendData(SendTarget.ToIndex, tUser.ArrayIndex, PrepareMessageLocaleMsg(MSG_HAS_GANADO_PUNTOS_ELO, Abs(eloDiff), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1695=Has ganado ¬1 puntos de ELO!
                        Else
                            If UserList(tUser.ArrayIndex).Stats.ELO < Abs(eloDiff) Then
                                eloDiff = -UserList(tUser.ArrayIndex).Stats.ELO
                            End If
                            Call SendData(SendTarget.ToIndex, tUser.ArrayIndex, PrepareMessageLocaleMsg(MSG_HAS_PERDIDO_PUNTOS_ELO, Abs(eloDiff), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1696=Has perdido ¬1 puntos de ELO!
                        End If
                        UserList(tUser.ArrayIndex).Stats.ELO = UserList(tUser.ArrayIndex).Stats.ELO + eloDiff
                    Else
                        Call SendData(SendTarget.ToIndex, tUser.ArrayIndex, PrepareMessageLocaleMsg(MSG_PARTICIPANTE_RETO_TIENE_NIVEL_MENOR_ELO_PERMANECE, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1697=Al menos un participante del reto tiene nivel menor a 35, tu ELO permanece igual.
                    End If
                End If
            Next
        End If
    End With
    ' Liberamos al final y fuera del With: la cola puede arrancar otro reto en esta misma sala
    If liberarSala Then
        Call SalaLiberada(Sala)
    End If
    If isTournamentFight Then
        Call OnTournamentFightFinished(tournamentFightIndex, ganador, tournamentIsDraw)
    End If
    Exit Sub
FinalizarReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FinalizarReto", Erl)
    ' Si falló a mitad de camino, no dejamos la sala trabada (la fase ya impide pagar de nuevo)
    If Retos.Salas(Sala).Fase = e_FaseReto.Finalizando Then
        Call SalaLiberada(Sala)
    End If
End Sub


Private Sub ResolveTimeoutTiebreak(ByVal Sala As Integer)
    On Error GoTo ResolveTimeoutTiebreak_Err
    Dim leftDamage    As Long
    Dim rightDamage   As Long
    Dim WinnerTeam    As e_EquipoReto
    Dim messageId     As Integer
    Dim messageExtra  As String
    Dim isDraw        As Boolean
    Dim indiceJugador As Integer
    leftDamage = GetTeamDamage(Sala, e_EquipoReto.Izquierda)
    rightDamage = GetTeamDamage(Sala, e_EquipoReto.Derecha)
    With Retos.Salas(Sala)
        If leftDamage <> rightDamage Then
            ' 1) Más daño infligido
            If leftDamage > rightDamage Then
                WinnerTeam = e_EquipoReto.Izquierda
                messageExtra = ArmarNombresEquipo(Sala, WinnerTeam) & Chr$(172) & PonerPuntos(leftDamage) & Chr$(172) & PonerPuntos(rightDamage)
            Else
                WinnerTeam = e_EquipoReto.Derecha
                messageExtra = ArmarNombresEquipo(Sala, WinnerTeam) & Chr$(172) & PonerPuntos(rightDamage) & Chr$(172) & PonerPuntos(leftDamage)
            End If
            messageId = MSG_RETO_DESEMPATE_DANIO
        ElseIf .RoundsPlayed > 0 Then
            ' 2) Ganador de la última ronda completa
            WinnerTeam = .LastRoundWinner
            messageId = MSG_RETO_DESEMPATE_ULTIMA_RONDA
            messageExtra = ArmarNombresEquipo(Sala, WinnerTeam)
        Else
            ' 3) Ni el daño ni las rondas los separan: empate (el puntaje queda en 0)
            isDraw = True
            MessageId = MSG_RETO_DESEMPATE_EMPATE
            messageExtra = vbNullString
        End If
        ' ObtenerGanador lee el signo del puntaje: negativo = izquierda, positivo = derecha
        If Not isDraw Then
            If WinnerTeam = e_EquipoReto.Derecha Then
                .Puntaje = 1
            Else
                .Puntaje = -1
            End If
        End If
        ' En el torneo no hay empate: los dos quedan descalificados y eso ya se anuncia aparte
        If IsDraw And .Origin = e_ChallengeOrigin.ChallengeOriginTournament Then Exit Sub
        ' Solo a los jugadores de la sala: el anuncio global lo hace FinalizarReto
        For indiceJugador = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                Call WriteLocaleMsg(.Jugadores(indiceJugador).ArrayIndex, messageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, messageExtra)
            End If
        Next
    End With
    Exit Sub
ResolveTimeoutTiebreak_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ResolveTimeoutTiebreak", Erl)
End Sub

Private Function GetTeamDamage(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Long
    On Error GoTo GetTeamDamage_Err
    Dim indiceJugador As Integer
    Dim teamDamage    As Long
    With Retos.Salas(Sala)
        ' El equipo izquierdo ocupa los índices pares y el derecho los impares
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                teamDamage = teamDamage + UserList(.Jugadores(indiceJugador).ArrayIndex).flags.ChallengeDamageDealt
            End If
        Next
    End With
    GetTeamDamage = teamDamage
    Exit Function
GetTeamDamage_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.GetTeamDamage", Erl)
End Function

Public Sub TirarItemsEnPos(ByVal UserIndex As Integer, ByVal x As Byte, ByVal y As Byte)
    On Error GoTo TirarItemsEnPos_Err
    Dim i         As Byte
    Dim NuevaPos  As t_WorldPos
    Dim MiObj     As t_Obj
    Dim ItemIndex As Integer
    Dim posItems  As t_WorldPos
    With UserList(UserIndex)
        posItems.Map = .pos.Map
        posItems.x = x
        posItems.y = y
        For i = 1 To .CurrentInventorySlots
            ItemIndex = .invent.Object(i).ObjIndex
            If ItemIndex > 0 Then
                If ItemSeCae(ItemIndex) And PirataCaeItem(UserIndex, i) And Not ItemNewbieProtegidoAlMorir(UserIndex, ItemIndex) Then
                    NuevaPos.x = 0
                    NuevaPos.y = 0
                    MiObj.amount = .invent.Object(i).amount
                    MiObj.ObjIndex = ItemIndex
                    MiObj.ElementalTags = .invent.Object(i).ElementalTags
                    Call Tilelibre(posItems, NuevaPos, MiObj, True, True, False)
                    If NuevaPos.x <> 0 And NuevaPos.y <> 0 Then
                        Call DropObj(UserIndex, i, MiObj.amount, NuevaPos.Map, NuevaPos.x, NuevaPos.y)
                        '  Si no hay lugar, quemamos el item del inventario (nada de mochilas gratis)
                    Else
                        Call QuitarUserInvItem(UserIndex, i, MiObj.amount)
                        Call UpdateUserInv(False, UserIndex, i)
                    End If
                End If
            End If
        Next i
    End With
    Exit Sub
TirarItemsEnPos_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.TirarItemsEnPos", Erl)
End Sub

Public Sub IniciarDepositoItems(ByVal Sala As Integer)
    On Error GoTo IniciarDepositoItems_Err
    Dim indiceJugador As Integer
    Dim ganador       As e_EquipoReto
    Dim posBanquero   As t_WorldPos
    With Retos.Salas(Sala)
        ' Primero la fase y el tiempo: si algo falla después, el timer igual cierra la sala
        .Fase = e_FaseReto.DepositoItems
        #If DEBUGGING Then
            .TiempoItems = TIEMPO_DEPOSITO_ITEMS_DBG
        #Else
            .TiempoItems = Retos.TiempoDepositoItems
        #End If
        ' Los items de quienes abandonaron se suman al botín de la fase de items
        Call DropHeldItems(Sala)
        ganador = ObtenerGanador(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                If UserList(.Jugadores(indiceJugador).ArrayIndex).flags.EquipoReto = ganador Then
                    Call WriteLocaleMsg(.Jugadores(indiceJugador).ArrayIndex, MSG_TIENES_MINUTO_LEVANTAR_ITEMS_PISO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(.TiempoItems)) ' Msg1972=Tienes ¬1 segundos para levantar los items del piso.
                End If
            End If
        Next
        posBanquero.map = .PosIzquierda.map
        posBanquero.x = ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x
        posBanquero.y = ((.PosDerecha.y - .PosIzquierda.y) \ 2) + .PosIzquierda.y
        Call SetNpcRef(.Banquero, SpawnNpc(NPC_BANQUERO_RETO, posBanquero, True, False))
    End With
    Exit Sub
IniciarDepositoItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IniciarDepositoItems", Erl)
End Sub

Public Sub TerminarTiempoAgarrarItems(ByVal Sala As Integer)
    On Error GoTo TerminarTiempoAgarrarItems_Err
    Dim indiceJugador As Integer
    Dim tUser         As t_UserReference
    With Retos.Salas(Sala)
        If .Fase <> e_FaseReto.DepositoItems Then Exit Sub
        .Fase = e_FaseReto.Finalizando
        .TiempoItems = 0
        If IsValidNpcRef(.Banquero) Then
            Call QuitarNPC(.Banquero.ArrayIndex, eChallenge)
        End If
        Call ClearNpcRef(.Banquero)
        ' Sacamos a los ganadores que siguen en la sala
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If IsValidUserRef(tUser) Then
                If UserList(tUser.ArrayIndex).flags.EnReto And UserList(tUser.ArrayIndex).flags.SalaReto = Sala Then
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    Call SacarDeReto(tUser.ArrayIndex)
                    Call DevolverPosAnterior(tUser.ArrayIndex)
                End If
            End If
        Next
    End With
    Call SalaLiberada(Sala)
    Exit Sub
TerminarTiempoAgarrarItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.TerminarTiempoAgarrarItems", Erl)
    ' Si falló a mitad de camino, no dejamos la sala trabada
    If Retos.Salas(Sala).Fase = e_FaseReto.Finalizando Then
        Call SalaLiberada(Sala)
    End If
End Sub

Public Sub AbandonarReto(ByVal UserIndex As Integer, ByVal Desconexion As Boolean)
    On Error GoTo AbandonarReto_Err
    Dim Sala             As Integer
    Dim Equipo           As e_EquipoReto
    Dim indiceJugador    As Integer
    Dim abandonMessageId As Integer
    Dim finalizar        As Boolean
    Sala = UserList(UserIndex).flags.SalaReto
    Equipo = UserList(UserIndex).flags.EquipoReto
    If Sala <= 0 Then
        Call SacarDeReto(UserIndex)
        Exit Sub
    End If
    ' En la fase de items el reto ya está pagado: solo sacamos al ganador
    If Retos.Salas(Sala).Fase = e_FaseReto.DepositoItems Then
        Call AbandonarDepositoItems(UserIndex, Sala)
        Exit Sub
    End If
    Call SacarDeReto(UserIndex)
    If Retos.Salas(Sala).Fase <> e_FaseReto.EnJuego Then Exit Sub
    If Not Desconexion Then
        Call WriteLocaleMsg(UserIndex, MSG_HAS_ABANDONADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1973=Has abandonado el reto.
    End If
    If Desconexion Then
        abandonMessageId = MSG_RETO_DESCALIFICADO_DESCONEXION
    Else
        abandonMessageId = MSG_RETO_JUGADOR_ABANDONO
    End If
    With Retos.Salas(Sala)
        ' Avisamos al resto antes de nada, así se enteran también cuando abandona el último de un equipo
        For indiceJugador = 0 To UBound(.Jugadores)
            If .Jugadores(indiceJugador).ArrayIndex <> UserIndex Then
                If IsValidUserRef(.Jugadores(indiceJugador)) Then
                    Call WriteLocaleMsg(.Jugadores(indiceJugador).ArrayIndex, abandonMessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(UserIndex).Name)
                End If
            End If
        Next
        ' Restamos un miembro al equipo y si llega a cero entonces procesamos la derrota
        If Equipo = e_EquipoReto.Izquierda Then
            If .TamañoEquipoIzq <= 1 Then
                .Puntaje = PUNTAJE_ABANDONO ' Forzamos la victoria del equipo derecho
                finalizar = True
            Else
                .TamañoEquipoIzq = .TamañoEquipoIzq - 1
            End If
        Else
            If .TamañoEquipoDer <= 1 Then
                .Puntaje = -PUNTAJE_ABANDONO ' Forzamos la victoria del equipo izquierdo
                finalizar = True
            Else
                .TamañoEquipoDer = .TamañoEquipoDer - 1
            End If
        End If
    End With
    ' Si era el último de su equipo, FinalizarReto lo procesa como perdedor (items y ELO incluidos)
    If finalizar Then
        Call FinalizarReto(Sala, False)
        Exit Sub
    End If
    ' Abandonar cuenta como perder: items y ELO, antes de sacarlo de la lista de la sala
    Call ApplyAbandonPenalty(UserIndex, Sala, Equipo)
    Call RevivirYLimpiar(UserIndex)
    Call DevolverPosAnterior(UserIndex)
    With Retos.Salas(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            If .Jugadores(indiceJugador).ArrayIndex = UserIndex Then
                Call SetUserRef(.Jugadores(indiceJugador), 0)
            End If
        Next
    End With
    ' Si en su equipo solo quedan muertos, la ronda es para el rival
    If Not EquipoTieneVivos(Sala, Equipo) Then
        Call ProcesarRondaGanada(Sala, EquipoContrario(Equipo))
    End If
    Exit Sub
AbandonarReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AbandonarReto", Erl)
End Sub

Private Sub SalaLiberada(ByVal Sala As Integer)
    On Error GoTo SalaLiberada_Err
    Dim Oferente       As Integer
    Dim NombreOferente As String
    With Retos.Salas(Sala)
        ' Nada de items sueltos para el próximo reto de esta sala
        If .Rules.DropItems Then
            Call ClearChallengeRoomFloor(Sala)
        End If
        If .HeldItemCount > 0 Then
            Call LogError("ModRetos.SalaLiberada: sala " & Sala & " liberada con " & .HeldItemCount & " items retenidos sin entregar")
            .HeldItemCount = 0
            Erase .HeldItems
            Erase .HeldItemTeams
        End If
        .Origin = e_ChallengeOrigin.ChallengeOriginNormal
        .OriginIndex = 0
        .EnUso = False
        .Fase = e_FaseReto.Inactiva
    End With
    ' Las arenas de torneo no cuentan como salas libres ni arrancan retos de la cola
    If Retos.Salas(Sala).TournamentOnly Then Exit Sub
    Retos.SalasLibres = Retos.SalasLibres + 1
    ' Probamos la cola en orden hasta que alguno pueda arrancar en esta sala
    Do While ListaDeEspera.count > 0 And Not Retos.Salas(Sala).EnUso
        Oferente = ListaDeEspera.Keys(0)
        NombreOferente = ListaDeEspera.item(Oferente)
        Call ListaDeEspera.Remove(Oferente)
        If EsOferenteEnColaValido(Oferente, NombreOferente) Then
            UserList(Oferente).flags.SolicitudReto.Estado = e_SolicitudRetoEstado.Enviada
            Call IniciarReto(Oferente, Sala)
        End If
    Loop
    Exit Sub
SalaLiberada_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.SalaLiberada", Erl)
End Sub

Public Function CanJoinChallenge(ByVal UserIndex As Integer, ByVal ShowMessage As Boolean) As Boolean
    On Error GoTo CanJoinChallenge_Err
    Dim messageId As Integer
    With UserList(UserIndex)
        If .pos.Map = 0 Or .pos.x = 0 Or .pos.y = 0 Then Exit Function
        If .flags.EnReto Then
            messageId = MSG_ENCUENTRAS_RETO ' Msg1974=Ya te encuentras en un reto.
        ElseIf .flags.EnConsulta Then
            messageId = MSG_NO_PUEDES_ACCEDER_RETO_CONSULTA ' Msg1975=No puedes acceder a un reto si estás en consulta.
        ElseIf .flags.jugando_captura = 1 Then
            messageId = MSG_NO_PUEDES_JUGAR_RETO_ESTANDO_EVENTO ' Msg1976=No puedes jugar un reto estando en un evento.
        ElseIf .flags.EnTorneo Then
            messageId = MSG_NO_PUEDES_IR_RETO_PARTICIPAS_TORNEO ' Msg1978=No puedes ir a un reto si participas de un torneo.
        ElseIf .Counters.Pena > 0 Or MapData(.pos.x, .pos.y, .pos.Map).trigger = CARCEL Then
            messageId = MSG_ENCARCELADO ' Msg1979=¡Estás encarcelado!
        ElseIf MapInfo(.pos.Map).Seguro = 0 Then
            messageId = MSG_NO_PUEDES_PARTICIPAR_RETO_MAPA_INSEGURO ' Msg1977=No puedes participar de un reto en un mapa inseguro.
        ElseIf .flags.Comerciando Then
            messageId = MSG_NO_PUEDES_REALIZAR_RETO_MOMENTO ' Msg1233=No puedes realizar un reto en este momento.
        End If
    End With
    If messageId <> 0 Then
        If ShowMessage Then
            Call WriteLocaleMsg(UserIndex, messageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
        End If
        Exit Function
    End If
    CanJoinChallenge = True
    Exit Function
CanJoinChallenge_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CanJoinChallenge", Erl)
End Function

Private Function IndiceJugadorEnSolicitud(ByVal UserIndex As Integer, ByVal Oferente As Integer) As Integer
    On Error GoTo IndiceJugadorEnSolicitud_Err
    Dim indiceJugador As Integer
    IndiceJugadorEnSolicitud = -1
    With UserList(Oferente).flags.SolicitudReto
        If .Estado <> e_SolicitudRetoEstado.Enviada Then Exit Function
        For indiceJugador = 0 To UBound(.Jugadores)
            If .Jugadores(indiceJugador).nombre = UserList(UserIndex).Name Then
                IndiceJugadorEnSolicitud = indiceJugador
                Exit Function
            End If
        Next
    End With
    Exit Function
IndiceJugadorEnSolicitud_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IndiceJugadorEnSolicitud", Erl)
End Function

Private Sub MensajeATodosSolicitud(ByVal Oferente As Integer, ByVal MessageId As Integer, ByVal MessageExtra As String, ByVal Fuente As e_FontTypeNames)
    On Error GoTo MensajeATodosSolicitud_Err
    Dim indiceJugador As Integer
    With UserList(Oferente).flags.SolicitudReto
        For indiceJugador = 0 To UBound(.Jugadores)
            If .Jugadores(indiceJugador).Aceptado Then
                Call WriteLocaleMsg(.Jugadores(indiceJugador).CurIndex.ArrayIndex, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, Fuente, MessageExtra)
            End If
        Next
        Call WriteLocaleMsg(Oferente, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, Fuente, MessageExtra)
    End With
    Exit Sub
MensajeATodosSolicitud_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.MensajeATodosSolicitud", Erl)
End Sub

Private Function TodosPuedenReto(ByVal Oferente As Integer) As Boolean
    On Error GoTo ErrHandler
    With UserList(Oferente).flags.SolicitudReto
        If Not CanJoinChallenge(Oferente, False) Then
            Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_NO_PUEDE_ENTRAR, UserList(Oferente).name)
            Exit Function
        ElseIf UserList(Oferente).Stats.GLD < .Apuesta Then
            Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_SIN_ORO, UserList(Oferente).name)
            Exit Function
        ElseIf .PocionesMaximas >= 0 Then
            If CountHealthPotions(Oferente) > .PocionesMaximas Then
                Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_DEMASIADAS_POCIONES, UserList(Oferente).name & Chr$(172) & .PocionesMaximas)
                Exit Function
            End If
        End If
        Dim i As Integer
        For i = 0 To UBound(.Jugadores)
            If Not CanJoinChallenge(.Jugadores(i).CurIndex.ArrayIndex, False) Then
                Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_NO_PUEDE_ENTRAR, UserList(.Jugadores(i).CurIndex.ArrayIndex).name)
                Exit Function
            ElseIf UserList(.Jugadores(i).CurIndex.ArrayIndex).Stats.GLD < .Apuesta Then
                Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_SIN_ORO, UserList(.Jugadores(i).CurIndex.ArrayIndex).name)
                Exit Function
            ElseIf .PocionesMaximas >= 0 Then
                If CountHealthPotions(.Jugadores(i).CurIndex.ArrayIndex) > .PocionesMaximas Then
                    Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_DEMASIADAS_POCIONES, UserList(.Jugadores(i).CurIndex.ArrayIndex).name & Chr$(172) & .PocionesMaximas)
                    Exit Function
                End If
            End If
        Next
        TodosPuedenReto = True
    End With
    Exit Function
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.TodosPuedenReto", Erl)
End Function

Private Function EquipoContrario(ByVal Equipo As e_EquipoReto) As e_EquipoReto
    On Error GoTo EquipoContrario_Err
    If Equipo = e_EquipoReto.Izquierda Then
        EquipoContrario = e_EquipoReto.Derecha
    Else
        EquipoContrario = e_EquipoReto.Izquierda
    End If
    Exit Function
EquipoContrario_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.EquipoContrario", Erl)
End Function

Private Function ObtenerTamañoEquipo(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Integer
    On Error GoTo ObtenerTamañoEquipo_Err
    If Equipo = e_EquipoReto.Izquierda Then
        ObtenerTamañoEquipo = Retos.Salas(Sala).TamañoEquipoIzq
    Else
        ObtenerTamañoEquipo = Retos.Salas(Sala).TamañoEquipoDer
    End If
    Exit Function
ObtenerTamañoEquipo_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ObtenerTamañoEquipo", Erl)
End Function

Private Sub RevivirYLimpiar(ByVal UserIndex As Integer)
    On Error GoTo RevivirYLimpiar_Err
    Call WriteStopped(UserIndex, False)
    ' Si está vivo
    If UserList(UserIndex).flags.Muerto = 0 Then
        Call LimpiarEstadosAlterados(UserIndex)
    End If
    ' Si está muerto lo revivimos, sino lo curamos
    Call RevivirUsuario(UserIndex)
    Exit Sub
RevivirYLimpiar_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.RevivirYLimpiar", Erl)
End Sub

Private Sub SacarDeReto(ByVal UserIndex As Integer)
    On Error GoTo SacarDeReto_Err
    With UserList(UserIndex)
        .flags.EnReto = False
        .flags.SalaReto = 0
        .Counters.CuentaRegresiva = SIN_CUENTA_REGRESIVA
    End With
    Exit Sub
SacarDeReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.SacarDeReto", Erl)
End Sub

' Indica si el usuario está peleando un combate de torneo
Public Function IsInTournamentFight(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsInTournamentFight_Err
    With UserList(UserIndex).flags
        If Not .EnReto Then Exit Function
        If .SalaReto <= 0 Then Exit Function
        IsInTournamentFight = (Retos.Salas(.SalaReto).Origin = e_ChallengeOrigin.ChallengeOriginTournament)
    End With
    Exit Function
IsInTournamentFight_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsInTournamentFight", Erl)
End Function

' Indica si el usuario está en un combate de torneo con la ronda en curso (sin contar la cuenta regresiva)
Public Function IsInLiveTournamentRound(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsInLiveTournamentRound_Err
    If Not IsInTournamentFight(UserIndex) Then Exit Function
    IsInLiveTournamentRound = Not IsInChallengeCountdown(UserIndex)
    Exit Function
IsInLiveTournamentRound_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsInLiveTournamentRound", Erl)
End Function

Private Function ObtenerGanador(ByVal Sala As Integer) As e_EquipoReto
    On Error GoTo ObtenerGanador_Err
    If Retos.Salas(Sala).Puntaje < 0 Then
        ObtenerGanador = e_EquipoReto.Izquierda
    Else
        ObtenerGanador = e_EquipoReto.Derecha
    End If
    Exit Function
ObtenerGanador_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ObtenerGanador", Erl)
End Function

Private Function EquipoTieneVivos(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Boolean
    On Error GoTo EquipoTieneVivos_Err
    Dim indiceJugador As Integer
    With Retos.Salas(Sala)
        ' El equipo izquierdo ocupa los índices pares y el derecho los impares
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                If UserList(.Jugadores(indiceJugador).ArrayIndex).flags.Muerto = 0 Then
                    EquipoTieneVivos = True
                    Exit Function
                End If
            End If
        Next
    End With
    Exit Function
EquipoTieneVivos_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.EquipoTieneVivos", Erl)
End Function

Private Function ArmarNombresEquipo(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As String
    On Error GoTo ArmarNombresEquipo_Err
    Dim indiceJugador As Integer
    Dim nombres       As String
    Dim ultimoNombre  As String
    With Retos.Salas(Sala)
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                If LenB(ultimoNombre) > 0 Then
                    nombres = nombres & IIf(LenB(nombres) > 0, ", ", vbNullString) & ultimoNombre
                End If
                ultimoNombre = UserList(.Jugadores(indiceJugador).ArrayIndex).name
            End If
        Next
    End With
    If LenB(nombres) > 0 Then
        ArmarNombresEquipo = nombres & " y " & ultimoNombre
    Else
        ArmarNombresEquipo = ultimoNombre
    End If
    Exit Function
ArmarNombresEquipo_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ArmarNombresEquipo", Erl)
End Function

Private Sub AbandonarDepositoItems(ByVal UserIndex As Integer, ByVal Sala As Integer)
    On Error GoTo AbandonarDepositoItems_Err
    Dim indiceJugador   As Integer
    Dim tUser           As t_UserReference
    Dim quedanGanadores As Boolean
    Call SacarDeReto(UserIndex)
    Call RevivirYLimpiar(UserIndex)
    Call DevolverPosAnterior(UserIndex)
    With Retos.Salas(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If tUser.ArrayIndex = UserIndex Then
                Call SetUserRef(.Jugadores(indiceJugador), 0)
            ElseIf IsValidUserRef(tUser) Then
                If UserList(tUser.ArrayIndex).flags.EnReto And UserList(tUser.ArrayIndex).flags.SalaReto = Sala Then
                    quedanGanadores = True
                End If
            End If
        Next
    End With
    If Not quedanGanadores Then
        Call TerminarTiempoAgarrarItems(Sala)
    End If
    Exit Sub
AbandonarDepositoItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AbandonarDepositoItems", Erl)
End Sub

Private Function EsOferenteEnColaValido(ByVal Oferente As Integer, ByVal NombreOferente As String) As Boolean
    On Error GoTo EsOferenteEnColaValido_Err
    Dim referencia As t_UserReference
    referencia = NameIndex(NombreOferente)
    If Not IsValidUserRef(referencia) Then Exit Function
    If referencia.ArrayIndex <> Oferente Then Exit Function
    If UserList(Oferente).flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.EnCola Then Exit Function
    EsOferenteEnColaValido = True
    Exit Function
EsOferenteEnColaValido_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.EsOferenteEnColaValido", Erl)
End Function

Private Function NombreRepetidoEnReto(ByVal NombreOferente As String, ByRef Jugadores() As String) As String
    On Error GoTo NombreRepetidoEnReto_Err
    Dim indiceJugador     As Integer
    Dim indiceComparacion As Integer
    For indiceJugador = 0 To UBound(Jugadores)
        If UCase$(Trim$(Jugadores(indiceJugador))) = UCase$(NombreOferente) Then
            NombreRepetidoEnReto = Jugadores(indiceJugador)
            Exit Function
        End If
        For indiceComparacion = indiceJugador + 1 To UBound(Jugadores)
            If UCase$(Trim$(Jugadores(indiceJugador))) = UCase$(Trim$(Jugadores(indiceComparacion))) Then
                NombreRepetidoEnReto = Jugadores(indiceJugador)
                Exit Function
            End If
        Next
    Next
    Exit Function
NombreRepetidoEnReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.NombreRepetidoEnReto", Erl)
End Function

Private Function CountHealthPotions(ByVal UserIndex As Integer) As Long
    On Error GoTo CountHealthPotions_Err
    Dim inventorySlot As Integer
    Dim itemIndex     As Integer
    Dim potionCount   As Long
    With UserList(UserIndex)
        For inventorySlot = 1 To .CurrentInventorySlots
            itemIndex = .invent.Object(inventorySlot).ObjIndex
            If itemIndex > 0 Then
                If ObjData(itemIndex).OBJType = e_OBJType.otPotions And ObjData(itemIndex).TipoPocion = e_PotionType.ModifiesHp Then
                    potionCount = potionCount + .invent.Object(inventorySlot).Amount
                End If
            End If
        Next
    End With
    CountHealthPotions = potionCount
    Exit Function
CountHealthPotions_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CountHealthPotions", Erl)
End Function

Public Function AreChallengeOpponents(ByVal FirstUserIndex As Integer, ByVal SecondUserIndex As Integer) As Boolean
    On Error GoTo AreChallengeOpponents_Err
    With UserList(FirstUserIndex).flags
        If Not .EnReto Or Not UserList(SecondUserIndex).flags.EnReto Then Exit Function
        If .SalaReto <> UserList(SecondUserIndex).flags.SalaReto Then Exit Function
        AreChallengeOpponents = (.EquipoReto <> UserList(SecondUserIndex).flags.EquipoReto)
    End With
    Exit Function
AreChallengeOpponents_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AreChallengeOpponents", Erl)
End Function

Public Function AreChallengeTeammates(ByVal FirstUserIndex As Integer, ByVal SecondUserIndex As Integer) As Boolean
    On Error GoTo AreChallengeTeammates_Err
    If FirstUserIndex = SecondUserIndex Then Exit Function
    With UserList(FirstUserIndex).flags
        If Not .EnReto Or Not UserList(SecondUserIndex).flags.EnReto Then Exit Function
        If .SalaReto <> UserList(SecondUserIndex).flags.SalaReto Then Exit Function
        AreChallengeTeammates = (.EquipoReto = UserList(SecondUserIndex).flags.EquipoReto)
    End With
    Exit Function
AreChallengeTeammates_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AreChallengeTeammates", Erl)
End Function


Public Function IsInChallengeFight(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsInChallengeFight_Err
    With UserList(UserIndex).flags
        If Not .EnReto Then Exit Function
        If .SalaReto <= 0 Then Exit Function
        IsInChallengeFight = (Retos.Salas(.SalaReto).Fase = e_FaseReto.EnJuego)
    End With
    Exit Function
IsInChallengeFight_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsInChallengeFight", Erl)
End Function


Public Function IsInChallengeCountdown(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsInChallengeCountdown_Err
    With UserList(UserIndex)
        If Not .flags.EnReto Then Exit Function
        ' La cuenta va de TiempoConteo a 0 (el "¡YA!" sale en 0) y después queda en SIN_CUENTA_REGRESIVA
        IsInChallengeCountdown = (.Counters.CuentaRegresiva >= 0)
    End With
    Exit Function
IsInChallengeCountdown_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsInChallengeCountdown", Erl)
End Function

Public Sub RegisterChallengeDamage(ByVal AttackerIndex As Integer, ByVal VictimIndex As Integer, ByVal DamageAmount As Long)
    On Error GoTo RegisterChallengeDamage_Err
    Dim effectiveDamage As Long
    If DamageAmount <= 0 Then Exit Sub
    If Not AreChallengeOpponents(AttackerIndex, VictimIndex) Then Exit Sub
    If Not IsInChallengeFight(AttackerIndex) Then Exit Sub
    ' Solo cuenta la vida que realmente le quitó: el golpe que sobra no suma
    effectiveDamage = DamageAmount
    If effectiveDamage > UserList(VictimIndex).Stats.MinHp Then
        effectiveDamage = UserList(VictimIndex).Stats.MinHp
    End If
    With UserList(AttackerIndex).flags
        .ChallengeDamageDealt = .ChallengeDamageDealt + effectiveDamage
    End With
    Exit Sub
RegisterChallengeDamage_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.RegisterChallengeDamage", Erl)
End Sub

Private Sub ApplyAbandonPenalty(ByVal UserIndex As Integer, ByVal Sala As Integer, ByVal Equipo As e_EquipoReto)
    On Error GoTo ApplyAbandonPenalty_Err
    Dim rivalTeam As e_EquipoReto
    Dim lostElo   As Long
    With Retos.Salas(Sala)
        ' Con caída de items, los items del que abandona quedan retenidos para la fase de items del ganador
        If .Rules.DropItems Then
            Call HoldAbandonedItems(UserIndex, Sala)
        End If
        If Not .Rules.AppliesElo Then Exit Sub
    End With
    If Not AreAllChallengersEloEligible(Sala) Then
        Call WriteLocaleMsg(UserIndex, MSG_PARTICIPANTE_RETO_TIENE_NIVEL_MENOR_ELO_PERMANECE, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1697=Al menos un participante del reto tiene nivel menor a 35, tu ELO permanece igual.
        Exit Sub
    End If
    ' Misma cuenta que FinalizarReto para un perdedor: tamaño del equipo rival por el ELO total del rival
    rivalTeam = EquipoContrario(Equipo)
    lostElo = ObtenerTamañoEquipo(Sala, rivalTeam) * (GetTeamElo(Sala, rivalTeam) * FACTOR_ELO)
    If lostElo > UserList(UserIndex).Stats.ELO Then
        lostElo = UserList(UserIndex).Stats.ELO
    End If
    UserList(UserIndex).Stats.ELO = UserList(UserIndex).Stats.ELO - lostElo
    Call WriteLocaleMsg(UserIndex, MSG_HAS_PERDIDO_PUNTOS_ELO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(lostElo)) ' Msg1696=Has perdido ¬1 puntos de ELO!
    Exit Sub
ApplyAbandonPenalty_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ApplyAbandonPenalty", Erl)
End Sub


Private Sub HoldAbandonedItems(ByVal UserIndex As Integer, ByVal Sala As Integer)
    On Error GoTo HoldAbandonedItems_Err
    Dim inventorySlot As Byte
    Dim itemIndex     As Integer
    Dim heldItem      As t_Obj
    Dim heldBefore    As Integer
    heldBefore = Retos.Salas(Sala).HeldItemCount
    With UserList(UserIndex)
        For inventorySlot = 1 To .CurrentInventorySlots
            itemIndex = .invent.Object(inventorySlot).ObjIndex
            If itemIndex > 0 Then
                ' Mismo criterio que la caída normal del reto (TirarItemsEnPos)
                If ItemSeCae(itemIndex) And PirataCaeItem(UserIndex, inventorySlot) And Not ItemNewbieProtegidoAlMorir(UserIndex, itemIndex) Then
                    heldItem.ObjIndex = itemIndex
                    heldItem.Amount = .invent.Object(inventorySlot).Amount
                    heldItem.elementalTags = .invent.Object(inventorySlot).elementalTags
                    Retos.Salas(Sala).HeldItemCount = Retos.Salas(Sala).HeldItemCount + 1
                    ReDim Preserve Retos.Salas(Sala).HeldItems(1 To Retos.Salas(Sala).HeldItemCount)
                    Retos.Salas(Sala).HeldItems(Retos.Salas(Sala).HeldItemCount) = heldItem
                    ReDim Preserve Retos.Salas(Sala).HeldItemTeams(1 To Retos.Salas(Sala).HeldItemCount)
                    Retos.Salas(Sala).HeldItemTeams(Retos.Salas(Sala).HeldItemCount) = .flags.EquipoReto
                    ' Sale del inventario en el momento: aunque se desconecte, no hay duplicado
                    Call QuitarUserInvItem(UserIndex, inventorySlot, heldItem.Amount)
                    Call UpdateUserInv(False, UserIndex, inventorySlot)
                End If
            End If
        Next
    End With
    If Retos.Salas(Sala).HeldItemCount > heldBefore Then
        Call WriteLocaleMsg(UserIndex, MSG_RETO_ITEMS_RETENIDOS, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg2369=Abandonaste un reto con caída de items: tus items quedan para el ganador.
    End If
    Exit Sub
HoldAbandonedItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.HoldAbandonedItems", Erl)
End Sub

Private Sub DropHeldItems(ByVal Sala As Integer)
    On Error GoTo DropHeldItems_Err
    Dim heldIndex As Integer
    Dim centerPos As t_WorldPos
    Dim freePos   As t_WorldPos
    With Retos.Salas(Sala)
        If .HeldItemCount <= 0 Then Exit Sub
        centerPos = GetChallengeRoomCenter(Sala)
        For heldIndex = 1 To .HeldItemCount
            freePos.x = 0
            freePos.y = 0
            Call Tilelibre(centerPos, freePos, .HeldItems(heldIndex), True, True, False)
            If freePos.x <> 0 And freePos.y <> 0 Then
                Call MakeObj(.HeldItems(heldIndex), freePos.Map, freePos.x, freePos.y, True)
            Else
                ' Sin lugar en la sala: se pierde, igual que en TirarItemsEnPos
                Call LogError("ModRetos.DropHeldItems: sin lugar en sala " & Sala & " para obj " & .HeldItems(heldIndex).ObjIndex & " x" & .HeldItems(heldIndex).Amount)
            End If
        Next
        .HeldItemCount = 0
        Erase .HeldItems
        Erase .HeldItemTeams
    End With
    Exit Sub
DropHeldItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.DropHeldItems", Erl)
End Sub


Private Sub DeliverHeldItemsOnDraw(ByVal Sala As Integer)
    On Error GoTo DeliverHeldItemsOnDraw_Err
    Dim heldIndex     As Integer
    Dim hasLeftHeld   As Boolean
    Dim hasRightHeld  As Boolean
    Dim receiverTeam  As e_EquipoReto
    Dim receiverIndex As Integer
    With Retos.Salas(Sala)
        If .HeldItemCount <= 0 Then Exit Sub
        For heldIndex = 1 To .HeldItemCount
            If .HeldItemTeams(heldIndex) = e_EquipoReto.Izquierda Then
                hasLeftHeld = True
            Else
                hasRightHeld = True
            End If
        Next
        For heldIndex = 1 To .HeldItemCount
            ' Abandonaron de los dos lados: cada equipo recupera lo de su compañero. Si no, va al rival.
            If hasLeftHeld And hasRightHeld Then
                receiverTeam = .HeldItemTeams(heldIndex)
            Else
                receiverTeam = EquipoContrario(.HeldItemTeams(heldIndex))
            End If
            receiverIndex = FindTeamMember(Sala, receiverTeam)
            If receiverIndex = 0 Then
                receiverIndex = FindTeamMember(Sala, EquipoContrario(receiverTeam))
            End If
            If receiverIndex > 0 Then
                If Not MeterItemEnInventario(receiverIndex, .HeldItems(heldIndex)) Then
                    Call TirarItemAlPiso(UserList(receiverIndex).pos, .HeldItems(heldIndex))
                End If
            Else
                Call LogError("ModRetos.DeliverHeldItemsOnDraw: sin receptor en sala " & Sala & " para obj " & .HeldItems(heldIndex).ObjIndex & " x" & .HeldItems(heldIndex).Amount)
            End If
        Next
        .HeldItemCount = 0
        Erase .HeldItems
        Erase .HeldItemTeams
    End With
    Exit Sub
DeliverHeldItemsOnDraw_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.DeliverHeldItemsOnDraw", Erl)
End Sub

Private Function FindTeamMember(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Integer
    On Error GoTo FindTeamMember_Err
    Dim indiceJugador As Integer
    With Retos.Salas(Sala)
        ' El equipo izquierdo ocupa los índices pares y el derecho los impares
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                FindTeamMember = .Jugadores(indiceJugador).ArrayIndex
                Exit Function
            End If
        Next
    End With
    Exit Function
FindTeamMember_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FindTeamMember", Erl)
End Function

Private Sub ClearChallengeRoomFloor(ByVal Sala As Integer)
    On Error GoTo ClearChallengeRoomFloor_Err
    Dim posX As Integer
    Dim posY As Integer
    With Retos.Salas(Sala)
        For posX = .PosIzquierda.x To .PosDerecha.x
            For posY = .PosIzquierda.y To .PosDerecha.y
                ' Solo casillas con objeto: EraseObj avisa al área aunque la casilla esté vacía
                If MapData(posX, posY, .PosIzquierda.Map).ObjInfo.ObjIndex > 0 Then
                    Call EraseObj(MapData(posX, posY, .PosIzquierda.Map).ObjInfo.Amount, .PosIzquierda.Map, posX, posY)
                End If
            Next
        Next
    End With
    Exit Sub
ClearChallengeRoomFloor_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ClearChallengeRoomFloor", Erl)
End Sub

Private Function GetChallengeRoomCenter(ByVal Sala As Integer) As t_WorldPos
    On Error GoTo GetChallengeRoomCenter_Err
    With Retos.Salas(Sala)
        GetChallengeRoomCenter.Map = .PosIzquierda.Map
        GetChallengeRoomCenter.x = ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x
        GetChallengeRoomCenter.y = ((.PosDerecha.y - .PosIzquierda.y) \ 2) + .PosIzquierda.y
    End With
    Exit Function
GetChallengeRoomCenter_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.GetChallengeRoomCenter", Erl)
End Function

Private Function GetTeamElo(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Long
    On Error GoTo GetTeamElo_Err
    Dim indiceJugador As Integer
    Dim teamElo       As Long
    With Retos.Salas(Sala)
        ' El equipo izquierdo ocupa los índices pares y el derecho los impares
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                teamElo = teamElo + UserList(.Jugadores(indiceJugador).ArrayIndex).Stats.ELO
            End If
        Next
    End With
    GetTeamElo = teamElo
    Exit Function
GetTeamElo_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.GetTeamElo", Erl)
End Function

Private Function AreAllChallengersEloEligible(ByVal Sala As Integer) As Boolean
    On Error GoTo AreAllChallengersEloEligible_Err
    Dim indiceJugador As Integer
    With Retos.Salas(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                If UserList(.Jugadores(indiceJugador).ArrayIndex).Stats.ELV < NIVEL_MINIMO_ELO Then Exit Function
            End If
        Next
    End With
    AreAllChallengersEloEligible = True
    Exit Function
AreAllChallengersEloEligible_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AreAllChallengersEloEligible", Erl)
End Function

Private Sub LoadBloodDuels(ByVal File As clsIniManager)
    On Error GoTo LoadBloodDuels_Err
    Dim DuelIndex   As Integer
    Dim duelCount   As Integer
    Dim sectionName As String
    BloodDuelCount = 0
    BloodDuelFee = val(File.GetValue("DuelosSangre", "Costo"))
    If BloodDuelFee < 0 Then BloodDuelFee = 0
    BloodDuelWaitSeconds = val(File.GetValue("DuelosSangre", "Espera"))
    If BloodDuelWaitSeconds <= 0 Then BloodDuelWaitSeconds = BLOOD_DUEL_WAIT_SECONDS_DEFAULT
    duelCount = val(File.GetValue("DuelosSangre", "Cantidad"))
    If duelCount <= 0 Then Exit Sub
    ReDim BloodDuels(1 To duelCount)
    For DuelIndex = 1 To duelCount
        sectionName = "DueloSangre" & DuelIndex
        With BloodDuels(DuelIndex)
            .Map = val(File.GetValue(sectionName, "Mapa"))
            .SlotX(1) = val(File.GetValue(sectionName, "Sangre1X"))
            .SlotY(1) = val(File.GetValue(sectionName, "Sangre1Y"))
            .SlotX(2) = val(File.GetValue(sectionName, "Sangre2X"))
            .SlotY(2) = val(File.GetValue(sectionName, "Sangre2Y"))
            .winnerPos.Map = val(File.GetValue(sectionName, "GanadorMapa"))
            .winnerPos.x = val(File.GetValue(sectionName, "GanadorX"))
            .winnerPos.y = val(File.GetValue(sectionName, "GanadorY"))
            .loserPos.Map = val(File.GetValue(sectionName, "PerdedorMapa"))
            .loserPos.x = val(File.GetValue(sectionName, "PerdedorX"))
            .loserPos.y = val(File.GetValue(sectionName, "PerdedorY"))
        End With
        Call ValidateBloodDuelConfig(DuelIndex)
    Next
    BloodDuelCount = duelCount
    Exit Sub
LoadBloodDuels_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.LoadBloodDuels", Erl)
End Sub

Private Sub ValidateBloodDuelConfig(ByVal DuelIndex As Integer)
    On Error GoTo ValidateBloodDuelConfig_Err
    Dim SlotIndex As Byte
    With BloodDuels(DuelIndex)
        For SlotIndex = 1 To BLOOD_DUEL_SLOT_COUNT
            If Not InMapBounds(.Map, .SlotX(SlotIndex), .SlotY(SlotIndex)) Then
                Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " sangre " & slotIndex & " fuera del mapa (" & .Map & "-" & .SlotX(slotIndex) & "-" & .SlotY(slotIndex) & ")")
            ElseIf MapData(.SlotX(SlotIndex), .SlotY(SlotIndex), .Map).trigger <> e_Trigger.DUELO_SANGRE Then
                Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " sangre " & slotIndex & " no tiene el trigger DUELO_SANGRE (" & .Map & "-" & .SlotX(slotIndex) & "-" & .SlotY(slotIndex) & ", trigger actual " & MapData(.SlotX(slotIndex), .SlotY(slotIndex), .Map).trigger & ")")
            End If
        Next
        If Not InMapBounds(.winnerPos.Map, .winnerPos.x, .winnerPos.y) Then
            Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " posicion de ganador invalida (" & .winnerPos.Map & "-" & .winnerPos.x & "-" & .winnerPos.y & ")")
        End If
        If Not InMapBounds(.loserPos.Map, .loserPos.x, .loserPos.y) Then
            Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " posicion de perdedor invalida (" & .loserPos.Map & "-" & .loserPos.x & "-" & .loserPos.y & ")")
        End If
    End With
    Exit Sub
ValidateBloodDuelConfig_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ValidateBloodDuelConfig", Erl)
End Sub

Private Function FindBloodDuelAt(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByRef SlotIndex As Byte) As Integer
    On Error GoTo FindBloodDuelAt_Err
    Dim DuelIndex As Integer
    Dim slotCheck As Byte
    SlotIndex = 0
    For DuelIndex = 1 To BloodDuelCount
        With BloodDuels(DuelIndex)
            If .Map = Map Then
                For slotCheck = 1 To BLOOD_DUEL_SLOT_COUNT
                    If .SlotX(slotCheck) = x And .SlotY(slotCheck) = y Then
                        SlotIndex = slotCheck
                        FindBloodDuelAt = DuelIndex
                        Exit Function
                    End If
                Next
            End If
        End With
    Next
    Exit Function
FindBloodDuelAt_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FindBloodDuelAt", Erl)
End Function

Public Sub HandleBloodDuelTile(ByVal UserIndex As Integer)
    On Error GoTo HandleBloodDuelTile_Err
    Dim DuelIndex       As Integer
    Dim SlotIndex       As Byte
    Dim otherSlotIndex  As Byte
    Dim otherReady      As Boolean
    Dim currentTick     As Long
    Dim waitSecondsStr  As String
    Dim FirstUserIndex  As Integer
    Dim SecondUserIndex As Integer
    With UserList(UserIndex)
        DuelIndex = FindBloodDuelAt(.pos.Map, .pos.x, .pos.y, SlotIndex)
    End With
    ' Trigger 42 que no figura en Retos.dat: se ignora
    If DuelIndex = 0 Then Exit Sub
    If Not CanStandForBloodDuel(UserIndex) Then Exit Sub
    If Not HasBloodDuelFee(UserIndex) Then
        Call RejectBloodDuelForFee(DuelIndex, SlotIndex, UserIndex)
        Exit Sub
    End If
    otherSlotIndex = BLOOD_DUEL_SLOT_COUNT + 1 - SlotIndex
    otherReady = IsBloodDuelSlotReady(DuelIndex, otherSlotIndex)
    With BloodDuels(DuelIndex)
        ' El rival dejó la sangre (caminando, muerto, teletransportado o desconectado)
        If Not otherReady Then
            If .Counting Then
                Call WriteLocaleMsg(UserIndex, MSG_BLOOD_DUEL_RIVAL_LEFT, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
                If IsValidUserRef(.Slots(otherSlotIndex)) Then
                    Call WriteLocaleMsg(.Slots(otherSlotIndex).ArrayIndex, MSG_BLOOD_DUEL_YOU_LEFT, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
                End If
                .Counting = False
            End If
            Call SetUserRef(.Slots(otherSlotIndex), 0)
        End If
        ' Toma del slot (una sola vez por llegada)
        If Not IsValidUserRef(.Slots(SlotIndex)) Or .Slots(SlotIndex).ArrayIndex <> UserIndex Then
            Call SetUserRef(.Slots(SlotIndex), UserIndex)
            .LastJoinedSlot = SlotIndex
            .RejectedUser(SlotIndex) = 0
            .Counting = False
            If Not otherReady Then
                Call WriteLocaleMsg(UserIndex, MSG_BLOOD_DUEL_WAITING_RIVAL, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
            End If
        End If
        If Not otherReady Then Exit Sub
        currentTick = GetTickCountRaw() And TICK_COUNT_MASK
        ' Se completó la pareja: arranca el conteo y se avisa a cada uno según quién llegó último
        If Not .Counting Then
            .StartTick = currentTick
            .Counting = True
            waitSecondsStr = CStr(BloodDuelWaitSeconds)
            Call WriteLocaleMsg(.Slots(.LastJoinedSlot).ArrayIndex, MSG_BLOOD_DUEL_ARE_YOU_READY, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, waitSecondsStr)
            Call WriteLocaleMsg(.Slots(BLOOD_DUEL_SLOT_COUNT + 1 - .LastJoinedSlot).ArrayIndex, MSG_BLOOD_DUEL_RIVAL_READY, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, waitSecondsStr)
            Exit Sub
        End If
        ' Vuelta del contador de ticks: se reinicia la referencia
        If currentTick < .StartTick Then
            .StartTick = currentTick
            Exit Sub
        End If
        If currentTick - .startTick < BloodDuelWaitSeconds * MILLISECONDS_PER_SECOND Then Exit Sub
        .Counting = False
        FirstUserIndex = .Slots(1).ArrayIndex
        SecondUserIndex = .Slots(2).ArrayIndex
    End With
    Call StartBloodDuel(DuelIndex, FirstUserIndex, SecondUserIndex)
    Exit Sub
HandleBloodDuelTile_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.HandleBloodDuelTile", Erl)
End Sub

Public Function IsBloodDuelRoom(ByVal Sala As Integer) As Boolean
    On Error GoTo IsBloodDuelRoom_Err
    If Sala <= 0 Or Sala > Retos.TotalSalas Then Exit Function
    IsBloodDuelRoom = (Retos.Salas(Sala).Origin = e_ChallengeOrigin.ChallengeOriginBloodDuel)
    Exit Function
IsBloodDuelRoom_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsBloodDuelRoom", Erl)
End Function

Private Function CanStandForBloodDuel(ByVal UserIndex As Integer) As Boolean
    On Error GoTo CanStandForBloodDuel_Err
    If UserList(UserIndex).flags.Muerto <> 0 Then Exit Function
    If EsGM(UserIndex) Then Exit Function
    If Not CanJoinChallenge(UserIndex, False) Then Exit Function
    CanStandForBloodDuel = True
    Exit Function
CanStandForBloodDuel_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CanStandForBloodDuel", Erl)
End Function

Private Function IsBloodDuelSlotReady(ByVal DuelIndex As Integer, ByVal SlotIndex As Byte) As Boolean
    On Error GoTo IsBloodDuelSlotReady_Err
    Dim slotUserIndex As Integer
    With BloodDuels(DuelIndex)
        If Not IsValidUserRef(.Slots(SlotIndex)) Then Exit Function
        slotUserIndex = .Slots(SlotIndex).ArrayIndex
        If UserList(slotUserIndex).pos.Map <> .Map Then Exit Function
        If UserList(slotUserIndex).pos.x <> .SlotX(SlotIndex) Then Exit Function
        If UserList(slotUserIndex).pos.y <> .SlotY(SlotIndex) Then Exit Function
    End With
    If Not CanStandForBloodDuel(slotUserIndex) Then Exit Function
    If Not HasBloodDuelFee(slotUserIndex) Then Exit Function
    IsBloodDuelSlotReady = True
    Exit Function
IsBloodDuelSlotReady_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsBloodDuelSlotReady", Erl)
End Function

Private Function FindFreeChallengeRoom() As Integer
    On Error GoTo FindFreeChallengeRoom_Err
    Dim Sala As Integer
    If Retos.SalasLibres <= 0 Then Exit Function
    For Sala = 1 To Retos.TotalSalas
        If Not Retos.Salas(Sala).EnUso And Not Retos.Salas(Sala).TournamentOnly Then
            FindFreeChallengeRoom = Sala
            Exit Function
        End If
    Next
    Exit Function
FindFreeChallengeRoom_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FindFreeChallengeRoom", Erl)
End Function

Private Sub StartBloodDuel(ByVal DuelIndex As Integer, ByVal FirstUserIndex As Integer, ByVal SecondUserIndex As Integer)
    On Error GoTo StartBloodDuel_Err
    Dim Sala             As Integer
    Dim challengePlayers() As t_UserReference
    Dim challengeRules   As t_ChallengeRules
    ' Sin sala libre no arranca: siguen parados y el conteo vuelve a correr
    If Not HasBloodDuelFee(FirstUserIndex) Or Not HasBloodDuelFee(SecondUserIndex) Then Exit Sub
    Sala = FindFreeChallengeRoom()
    If Sala = 0 Then Exit Sub
    ReDim challengePlayers(0 To 1)
    Call SetUserRef(challengePlayers(0), FirstUserIndex)
    Call SetUserRef(challengePlayers(1), SecondUserIndex)
    challengeRules = BuildBloodDuelChallengeRules()
    Call SetUserRef(BloodDuels(DuelIndex).Slots(1), 0)
    Call SetUserRef(BloodDuels(DuelIndex).Slots(2), 0)
    Call StartChallengeFight(Sala, challengePlayers, challengeRules, e_ChallengeOrigin.ChallengeOriginBloodDuel, DuelIndex)
    Call ChargeBloodDuelFee(FirstUserIndex)
    Call ChargeBloodDuelFee(SecondUserIndex)
    Call AnnounceBloodDuel(BloodDuels(DuelIndex).Map, MSG_BLOOD_DUEL_ANNOUNCE_START, UserList(FirstUserIndex).Name, UserList(SecondUserIndex).Name)
    Exit Sub
StartBloodDuel_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.StartBloodDuel", Erl)
End Sub

' Anuncia un duelo de sangre solo a los jugadores que están en el mapa de las sangres
Private Sub AnnounceBloodDuel(ByVal Map As Integer, ByVal messageId As Integer, ByVal firstName As String, ByVal secondName As String)
    On Error GoTo AnnounceBloodDuel_Err
    Call SendData(SendTarget.ToMap, Map, PrepareMessageLocaleMsg(messageId, firstName & Chr$(172) & secondName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    Exit Sub
AnnounceBloodDuel_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AnnounceBloodDuel", Erl)
End Sub

Private Function BuildBloodDuelChallengeRules() As t_ChallengeRules
    On Error GoTo BuildBloodDuelChallengeRules_Err
    BuildBloodDuelChallengeRules.Bet = 0
    BuildBloodDuelChallengeRules.MaxPotions = BLOOD_DUEL_NO_POTION_LIMIT
    BuildBloodDuelChallengeRules.DropItems = False
    BuildBloodDuelChallengeRules.MaxRounds = BLOOD_DUEL_ROUNDS
    BuildBloodDuelChallengeRules.WinsToWin = BLOOD_DUEL_ROUNDS
    BuildBloodDuelChallengeRules.AppliesElo = True
    BuildBloodDuelChallengeRules.AllowsDraw = True
    BuildBloodDuelChallengeRules.AnnounceResult = False
    ' En la sangre no se gastan pociones ni provisiones (1v1 y futuros 2v2)
    BuildBloodDuelChallengeRules.KeepsConsumables = True
    Exit Function
BuildBloodDuelChallengeRules_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.BuildBloodDuelChallengeRules", Erl)
End Function


Public Sub StartTournamentChallenge(ByVal Sala As Integer, ByRef Players() As t_UserReference, ByVal RoundsPerFight As Byte, ByVal FightIndex As Integer)
    On Error GoTo StartTournamentChallenge_Err
    Dim challengeRules As t_ChallengeRules
    challengeRules = BuildTournamentChallengeRules(RoundsPerFight)
    Call StartChallengeFight(Sala, Players, challengeRules, e_ChallengeOrigin.ChallengeOriginTournament, FightIndex)
    Exit Sub
StartTournamentChallenge_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.StartTournamentChallenge", Erl)
End Sub

Private Function BuildTournamentChallengeRules(ByVal RoundsPerFight As Byte) As t_ChallengeRules
    On Error GoTo BuildTournamentChallengeRules_Err
    If RoundsPerFight = 0 Then RoundsPerFight = 1
    BuildTournamentChallengeRules.Bet = 0
    BuildTournamentChallengeRules.MaxPotions = TOURNAMENT_NO_POTION_LIMIT
    BuildTournamentChallengeRules.DropItems = False
    ' Al mejor de N: gana quien llega a la mitad más una
    BuildTournamentChallengeRules.MaxRounds = RoundsPerFight
    BuildTournamentChallengeRules.WinsToWin = (RoundsPerFight \ 2) + 1
    BuildTournamentChallengeRules.AppliesElo = False
    ' Sin empate: daño, después última ronda; si nada los separa, los dos quedan descalificados
    BuildTournamentChallengeRules.AllowsDraw = False
    BuildTournamentChallengeRules.AnnounceResult = False
    BuildTournamentChallengeRules.KeepsConsumables = False
    Exit Function
BuildTournamentChallengeRules_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.BuildTournamentChallengeRules", Erl)
End Function

Public Function FindFreeTournamentArena(ByVal allowSecondary As Boolean) As Integer
    On Error GoTo FindFreeTournamentArena_Err
    Dim Sala As Integer
    For Sala = 1 To Retos.TotalSalas
        With Retos.Salas(Sala)
            If .TournamentOnly And Not .EnUso Then
                ' Semifinal y final solo en la principal
                If allowSecondary Or .IsMainArena Then
                    FindFreeTournamentArena = Sala
                    Exit Function
                End If
            End If
        End With
    Next
    Exit Function
FindFreeTournamentArena_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FindFreeTournamentArena", Erl)
End Function

Public Function IsTournamentRoom(ByVal Sala As Integer) As Boolean
    On Error GoTo IsTournamentRoom_Err
    If Sala <= 0 Or Sala > Retos.TotalSalas Then Exit Function
    IsTournamentRoom = (Retos.Salas(Sala).Origin = e_ChallengeOrigin.ChallengeOriginTournament)
    Exit Function
IsTournamentRoom_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsTournamentRoom", Erl)
End Function

Public Sub CancelTournamentFights()
    On Error GoTo CancelTournamentFights_Err
    Dim Sala          As Integer
    Dim indiceJugador As Integer
    Dim tUser         As t_UserReference
    For Sala = 1 To Retos.TotalSalas
        If Retos.Salas(Sala).EnUso And Retos.Salas(Sala).Origin = e_ChallengeOrigin.ChallengeOriginTournament Then
            With Retos.Salas(Sala)
                ' Con la fase en Finalizando, un FinalizarReto tardío no hace nada ni avisa al torneo
                .Fase = e_FaseReto.Finalizando
                For indiceJugador = 0 To UBound(.Jugadores)
                    tUser = .Jugadores(indiceJugador)
                    If IsValidUserRef(tUser) Then
                        Call RevivirYLimpiar(tUser.ArrayIndex)
                        Call SacarDeReto(tUser.ArrayIndex)
                    End If
                Next
            End With
            Call SalaLiberada(Sala)
        End If
    Next
    Exit Sub
CancelTournamentFights_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CancelTournamentFights", Erl)
End Sub

Private Sub FinishBloodDuel(ByVal Sala As Integer)
    On Error GoTo FinishBloodDuel_Err
    Dim indiceJugador  As Integer
    Dim tUser          As t_UserReference
    Dim ganador        As e_EquipoReto
    Dim esEmpate       As Boolean
    Dim DuelIndex      As Integer
    Dim hasDuelConfig  As Boolean
    Dim winnerPos      As t_WorldPos
    Dim loserPos       As t_WorldPos
    Dim duelMap        As Integer
    Dim leftName       As String
    Dim rightName      As String
    With Retos.Salas(Sala)
        If .Fase <> e_FaseReto.EnJuego Then Exit Sub
        .Fase = e_FaseReto.Finalizando
        DuelIndex = .OriginIndex
        ' Si se recargó Retos.dat durante el duelo, se vuelve a la posición anterior
        hasDuelConfig = (DuelIndex >= 1 And DuelIndex <= BloodDuelCount)
        If hasDuelConfig Then
            winnerPos = BloodDuels(DuelIndex).winnerPos
            loserPos = BloodDuels(DuelIndex).loserPos
            duelMap = BloodDuels(DuelIndex).Map
        End If
        leftName = ArmarNombresEquipo(Sala, e_EquipoReto.Izquierda)
        rightName = ArmarNombresEquipo(Sala, e_EquipoReto.Derecha)
        ' Empate solo si se agota el tiempo: ambos vuelven vivos a la posición del ganador
        esEmpate = (.Puntaje = 0)
        ganador = ObtenerGanador(Sala)
        Call ApplyBloodDuelElo(Sala, ganador, esEmpate)
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If IsValidUserRef(tUser) Then
                If esEmpate Or UserList(tUser.ArrayIndex).flags.EquipoReto = ganador Then
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    Call SacarDeReto(tUser.ArrayIndex)
                    If hasDuelConfig Then
                        Call WarpToLegalPos(tUser.ArrayIndex, winnerPos.Map, winnerPos.x, winnerPos.y, True)
                    Else
                        Call DevolverPosAnterior(tUser.ArrayIndex)
                    End If
                Else
                    ' El perdedor no se revive: vuelve muerto cerca de la iglesia
                    Call WriteStopped(tUser.ArrayIndex, False)
                    Call SacarDeReto(tUser.ArrayIndex)
                    If hasDuelConfig Then
                        Call WarpToLegalPos(tUser.ArrayIndex, loserPos.Map, loserPos.x, loserPos.y, True)
                    Else
                        Call DevolverPosAnterior(tUser.ArrayIndex)
                    End If
                End If
            End If
        Next
        .Origin = e_ChallengeOrigin.ChallengeOriginNormal
        .OriginIndex = 0
    End With
    If hasDuelConfig Then
        If esEmpate Then
            Call AnnounceBloodDuel(duelMap, MSG_BLOOD_DUEL_ANNOUNCE_DRAW, leftName, rightName)
        ElseIf ganador = e_EquipoReto.Izquierda Then
            Call AnnounceBloodDuel(duelMap, MSG_BLOOD_DUEL_ANNOUNCE_RESULT, leftName, rightName)
        Else
            Call AnnounceBloodDuel(duelMap, MSG_BLOOD_DUEL_ANNOUNCE_RESULT, rightName, leftName)
        End If
    End If
    Call SalaLiberada(Sala)
    Exit Sub
FinishBloodDuel_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FinishBloodDuel", Erl)
    If Retos.Salas(Sala).Fase = e_FaseReto.Finalizando Then
        Retos.Salas(Sala).Origin = e_ChallengeOrigin.ChallengeOriginNormal
        Retos.Salas(Sala).OriginIndex = 0
        Call SalaLiberada(Sala)
    End If
End Sub

Private Sub ApplyBloodDuelElo(ByVal Sala As Integer, ByVal ganador As e_EquipoReto, ByVal esEmpate As Boolean)
    On Error GoTo ApplyBloodDuelElo_Err
    Dim leftUser   As t_UserReference
    Dim rightUser  As t_UserReference
    Dim leftIndex  As Integer
    Dim rightIndex As Integer
    Dim leftElo    As Long
    Dim rightElo   As Long
    Dim winnerIndex    As Integer
    Dim loserIndex     As Integer
    Dim transferredElo As Long
    Dim isRanked       As Boolean
    With Retos.Salas(Sala)
        If Not .Rules.AppliesElo Then Exit Sub
        If UBound(.Jugadores) < 1 Then Exit Sub
        ' Índice 0 = equipo izquierdo, índice 1 = equipo derecho
        leftUser = .Jugadores(0)
        rightUser = .Jugadores(1)
    End With
    If Not IsValidUserRef(leftUser) Or Not IsValidUserRef(rightUser) Then Exit Sub
    leftIndex = leftUser.ArrayIndex
    rightIndex = rightUser.ArrayIndex
    leftElo = UserList(leftIndex).Stats.ELO
    rightElo = UserList(rightIndex).Stats.ELO
    ' Sin ELO: empate, alguno con nivel menor al mínimo o diferencia mayor al tope
    isRanked = Not esEmpate
    If isRanked Then isRanked = AreAllChallengersEloEligible(Sala)
    If isRanked Then isRanked = (Abs(leftElo - rightElo) <= BLOOD_DUEL_MAX_ELO_DIFF)
    If Not isRanked Then
        Call WriteLocaleMsg(leftIndex, MSG_BLOOD_DUEL_NO_ELO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
        Call WriteLocaleMsg(rightIndex, MSG_BLOOD_DUEL_NO_ELO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
        Exit Sub
    End If
    If ganador = e_EquipoReto.Izquierda Then
        winnerIndex = leftIndex
        loserIndex = rightIndex
        transferredElo = CalculateEloDelta(leftElo, rightElo, 1)
    Else
        winnerIndex = rightIndex
        loserIndex = leftIndex
        transferredElo = CalculateEloDelta(rightElo, leftElo, 1)
    End If
    ' Suma cero: el ganador solo recibe lo que el perdedor realmente puede perder
    If transferredElo > UserList(loserIndex).Stats.ELO Then
        transferredElo = UserList(loserIndex).Stats.ELO
    End If
    ' Si no hay nada para transferir (perdedor en 0), el duelo no movió ELO
    If transferredElo <= 0 Then
        Call WriteLocaleMsg(winnerIndex, MSG_BLOOD_DUEL_NO_ELO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
        Call WriteLocaleMsg(loserIndex, MSG_BLOOD_DUEL_NO_ELO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
        Exit Sub
    End If
    Call ApplyEloDeltaToUser(winnerIndex, transferredElo)
    Call ApplyEloDeltaToUser(loserIndex, -transferredElo)
    Exit Sub
ApplyBloodDuelElo_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ApplyBloodDuelElo", Erl)
End Sub

Private Function CalculateEloDelta(ByVal playerElo As Long, ByVal rivalElo As Long, ByVal Score As Double) As Long
    On Error GoTo CalculateEloDelta_Err
    Dim expectedScore As Double
    ' ELO estándar: resultado esperado según la diferencia de rating
    expectedScore = 1 / (1 + 10 ^ (CDbl(rivalElo - playerElo) / BLOOD_DUEL_ELO_SCALE))
    CalculateEloDelta = CLng(BLOOD_DUEL_ELO_K * (Score - expectedScore))
    Exit Function
CalculateEloDelta_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CalculateEloDelta", Erl)
End Function

Private Sub ApplyEloDeltaToUser(ByVal UserIndex As Integer, ByVal eloDelta As Long)
    On Error GoTo ApplyEloDeltaToUser_Err
    With UserList(UserIndex)
        ' El ELO nunca queda negativo
        If eloDelta < 0 And .Stats.ELO < Abs(eloDelta) Then
            eloDelta = -.Stats.ELO
        End If
        .Stats.ELO = .Stats.ELO + eloDelta
        ' Un solo strExtra: puntos y ELO final separados por Chr$(172)
        If eloDelta >= 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_BLOOD_DUEL_ELO_WON, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(eloDelta) & Chr$(172) & CStr(.Stats.ELO)) ' Msg2394=Ganaste ¬1 puntos de ELO. Tu ELO quedó en: ¬2
        Else
            Call WriteLocaleMsg(UserIndex, MSG_BLOOD_DUEL_ELO_LOST, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(Abs(eloDelta)) & Chr$(172) & CStr(.Stats.ELO)) ' Msg2395=Perdiste ¬1 puntos de ELO. Tu ELO quedó en: ¬2
        End If
    End With
    Exit Sub
ApplyEloDeltaToUser_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ApplyEloDeltaToUser", Erl)
End Sub

Public Function IsInBloodDuel(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsInBloodDuel_Err
    With UserList(UserIndex).flags
        If Not .EnReto Then Exit Function
        IsInBloodDuel = IsBloodDuelRoom(.SalaReto)
    End With
    Exit Function
IsInBloodDuel_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsInBloodDuel", Erl)
End Function

Public Function IsChallengeMap(ByVal Map As Integer) As Boolean
    On Error GoTo IsChallengeMap_Err
    Dim Sala As Integer
    For Sala = 1 To Retos.TotalSalas
        If Retos.Salas(Sala).PosIzquierda.Map = Map Then
            IsChallengeMap = True
            Exit Function
        End If
    Next
    Exit Function
IsChallengeMap_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsChallengeMap", Erl)
End Function

Public Function IsChallengeConsumableFree(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsChallengeConsumableFree_Err
    With UserList(UserIndex).flags
        If Not .EnReto Then Exit Function
        If .SalaReto <= 0 Or .SalaReto > Retos.TotalSalas Then Exit Function
        IsChallengeConsumableFree = Retos.Salas(.SalaReto).Rules.KeepsConsumables
    End With
    Exit Function
IsChallengeConsumableFree_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsChallengeConsumableFree", Erl)
End Function

Private Function HasBloodDuelFee(ByVal UserIndex As Integer) As Boolean
    On Error GoTo HasBloodDuelFee_Err
    HasBloodDuelFee = (UserList(UserIndex).Stats.GLD >= BloodDuelFee)
    Exit Function
HasBloodDuelFee_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.HasBloodDuelFee", Erl)
End Function

Private Sub RejectBloodDuelForFee(ByVal DuelIndex As Integer, ByVal SlotIndex As Byte, ByVal UserIndex As Integer)
    On Error GoTo RejectBloodDuelForFee_Err
    Dim mustLeave    As Boolean
    Dim isNewArrival As Boolean
    Dim currentTick  As Long
    Dim exitPos      As t_WorldPos
    currentTick = GetTickCountRaw() And TICK_COUNT_MASK
    With BloodDuels(DuelIndex)
        exitPos = .winnerPos
        ' Es una llegada nueva si es otro jugador o si se había ido de la sangre
        isNewArrival = (.RejectedUser(SlotIndex) <> UserIndex)
        If currentTick < .RejectLastTick(SlotIndex) Then isNewArrival = True
        If currentTick - .RejectLastTick(SlotIndex) > BLOOD_DUEL_REJECT_GAP_MS Then isNewArrival = True
        If isNewArrival Then
            .RejectedUser(SlotIndex) = UserIndex
            .RejectStartTick(SlotIndex) = 0
        End If
        .RejectLastTick(SlotIndex) = currentTick
        ' Con alguien en la otra sangre corre la misma espera que en un duelo (Espera en Retos.dat)
        If Not IsBloodDuelTileOccupied(DuelIndex, BLOOD_DUEL_SLOT_COUNT + 1 - SlotIndex) Then
            .RejectStartTick(SlotIndex) = 0
        ElseIf .RejectStartTick(SlotIndex) = 0 Or currentTick < .RejectStartTick(SlotIndex) Then
            .RejectStartTick(SlotIndex) = currentTick
        ElseIf currentTick - .RejectStartTick(SlotIndex) >= BloodDuelWaitSeconds * MILLISECONDS_PER_SECOND Then
            mustLeave = InMapBounds(exitPos.Map, exitPos.x, exitPos.y)
        End If
        ' Se avisa una sola vez, al sacarlo de la sangre
        If mustLeave Then
            Call WriteLocaleMsg(UserIndex, MSG_BLOOD_DUEL_NOT_ENOUGH_GOLD, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(BloodDuelFee))
        End If
        ' Si tenía la sangre tomada (gastó el oro estando parado), la pierde
        If IsValidUserRef(.Slots(SlotIndex)) Then
            If .Slots(SlotIndex).ArrayIndex = UserIndex Then
                Call SetUserRef(.Slots(SlotIndex), 0)
                .Counting = False
            End If
        End If
        If mustLeave Then .RejectedUser(SlotIndex) = 0
    End With
    If mustLeave Then Call WarpToLegalPos(UserIndex, exitPos.Map, exitPos.x, exitPos.y, True)
    Exit Sub
RejectBloodDuelForFee_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.RejectBloodDuelForFee", Erl)
End Sub

' Indica si hay un jugador parado en la sangre, pueda o no pagar el duelo
Private Function IsBloodDuelTileOccupied(ByVal DuelIndex As Integer, ByVal SlotIndex As Byte) As Boolean
    On Error GoTo IsBloodDuelTileOccupied_Err
    With BloodDuels(DuelIndex)
        If Not InMapBounds(.Map, .SlotX(SlotIndex), .SlotY(SlotIndex)) Then Exit Function
        IsBloodDuelTileOccupied = (MapData(.SlotX(SlotIndex), .SlotY(SlotIndex), .Map).UserIndex > 0)
    End With
    Exit Function
IsBloodDuelTileOccupied_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsBloodDuelTileOccupied", Erl)
End Function

Private Sub ChargeBloodDuelFee(ByVal UserIndex As Integer)
    On Error GoTo ChargeBloodDuelFee_Err
    If BloodDuelFee <= 0 Then Exit Sub
    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - BloodDuelFee
    Call WriteUpdateGold(UserIndex)
    Call WriteLocaleMsg(UserIndex, MSG_BLOOD_DUEL_FEE_PAID, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(BloodDuelFee))
    Exit Sub
ChargeBloodDuelFee_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ChargeBloodDuelFee", Erl)
End Sub
