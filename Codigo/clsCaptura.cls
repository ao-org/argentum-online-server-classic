VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsCaptura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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
Private participantes     As Collection
Private cantidad_rondas   As Byte
Private nivel_minimo      As Byte
Private nivel_maximo      As Byte
Private max_participantes As Byte
Private min_participantes As Byte
Private tiempo_espera     As Integer
Private tiempo_ronda      As Integer
Private precio            As Long
Private ronda_actual      As Byte
Private reintentos        As Byte

Private Enum estadoCaptura
    Inscripcion = 1
    IniciaRonda = 2
    EnJuego = 3
    Finalizado = 4
End Enum

Private Enum e_CancelarCaptura
    CanceladoAbruto = -1
    FaltaJugadoresInscripcion = -2
End Enum

Private Estado                  As estadoCaptura
Private contadorBandera(1 To 2) As Integer
Private rondasGanadas(1 To 2)   As Integer
Private colorEquipo(1 To 2)     As String
Private mapaEquipo(1 To 2)      As Integer
Private xEquipo(1 To 2)         As Byte
Private yEquipo(1 To 2)         As Byte
Private objEquipo(1 To 2)       As Integer

Private Sub Class_Initialize()
    Set participantes = New Collection
    colorEquipo(1) = "azul"
    colorEquipo(2) = "rojo"
    mapaEquipo(1) = MAP_TEAM_1
    mapaEquipo(2) = MAP_TEAM_2
    xEquipo(1) = X_BANDERA_1
    xEquipo(2) = X_BANDERA_2
    yEquipo(1) = Y_BANDERA_1
    yEquipo(2) = Y_BANDERA_2
    objEquipo(1) = OBJ_CAPTURA_BANDERA_1
    objEquipo(2) = OBJ_CAPTURA_BANDERA_2
End Sub

Public Function GetPlayer(ByVal UserIndex As Integer) As clsCapturaParticipante
    Set GetPlayer = participantes.Item(CStr(UserIndex))
End Function

Public Sub eliminarParticipante(ByRef player As clsCapturaParticipante)
    If player Is Nothing Then
        Exit Sub
    End If
    If player.IsValid Then
        Call tirarBandera(player.PlayerIndex)
        UserList(player.PlayerIndex).flags.jugando_captura = 0
        UserList(player.PlayerIndex).flags.CurrentTeam = 0
        Call WarpUserChar(player.PlayerIndex, player.LastPosMap, player.LastPosX, player.LastPosY)
    End If
    Call participantes.Remove(CStr(player.PlayerIndex))
End Sub

Public Sub PasarSegundo()
    On Error GoTo PasarSegundo_Err
    Dim participante As clsCapturaParticipante
    If Estado = Inscripcion Then
        tiempo_espera = tiempo_espera - 1
        If tiempo_espera Mod CAPTURA_AVISO_INTERVALO = 0 And tiempo_espera > CAPTURA_CUENTA_FINAL Then
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_SEGUNDOS_CIERRAN_INSCRIPCIONES_EVENTO_CAPTURA_BANDERA, tiempo_espera, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1707
        ElseIf tiempo_espera <= CAPTURA_CUENTA_FINAL And tiempo_espera > 0 Then
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_CERRAMOS_INSCRIPCIONES, tiempo_espera, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1708
        ElseIf tiempo_espera = 0 Then
            If participantes.count < min_participantes Then
                reintentos = reintentos + 1
                If reintentos >= CAPTURA_MAX_REINTENTOS Then
                    Call finalizarCaptura(e_CancelarCaptura.FaltaJugadoresInscripcion)
                Else
                    tiempo_espera = CAPTURA_TIEMPO_EXTENSION
                    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EXTENDIERON_INSCRIPCIONES_FALTA_PARTICIPANTES, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1709
                End If
            Else
                Call iniciarCaptura
            End If
        End If
    ElseIf Estado = IniciaRonda Then
        tiempo_ronda = tiempo_ronda - 1
        If tiempo_ronda Mod CAPTURA_AVISO_INTERVALO = 0 And tiempo_ronda > CAPTURA_CUENTA_FINAL Then
            Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_SEGUNDOS_COMIENZA_RONDA, tiempo_ronda & "¬" & ronda_actual, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1710
        ElseIf tiempo_ronda <= CAPTURA_CUENTA_FINAL And tiempo_ronda > 0 Then
            Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_RONDA_COMIENZA, tiempo_ronda, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1711
        ElseIf tiempo_ronda = 0 Then
            Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_YAAA, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1712
            For Each participante In participantes
                If participante.IsValid Then
                    Call enviarUsuarioBase(participante.PlayerIndex)
                End If
            Next participante
            Estado = EnJuego
        End If
    ElseIf Estado = EnJuego Then
        Dim team                  As Byte
        Dim estaEnBandera(1 To 2) As Boolean
        For Each participante In participantes
            If participante.IsValid Then
                With UserList(participante.PlayerIndex)
                    team = .flags.CurrentTeam
                    If team = 1 Or team = 2 Then
                        If .pos.Map = mapaEquipo(team) Then 'Si estoy en mi mapa
                            If Abs(.pos.x - xEquipo(team)) <= CAPTURA_BASE_RANGO_X And Abs(.pos.y - yEquipo(team)) <= CAPTURA_BASE_RANGO_Y Then 'Y estoy cerca de mi base
                                If TieneObjetos(objEquipo(IIf(team = 1, 2, 1)), 1, participante.PlayerIndex) Then 'Y tengo la bandera enemiga
                                    contadorBandera(team) = contadorBandera(team) + 1
                                    estaEnBandera(team) = True
                                    If contadorBandera(team) >= CAPTURA_TIEMPO_BANDERA Then
                                        'finalizarRonda reinicia la ronda o termina el evento: no seguir recorriendo
                                        Call finalizarRonda(team)
                                        Exit Sub
                                    End If
                                    Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_ATENCION_EQUIPO_TIENE_BANDERA_ENEMIGA_BASE, .name & "¬" & colorEquipo(team) & "¬" & (CAPTURA_TIEMPO_BANDERA _
                                            - contadorBandera(team)), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1713
                                End If
                            End If
                        ElseIf .flags.jugando_captura_timer > 0 Then
                            .flags.jugando_captura_timer = .flags.jugando_captura_timer - 1
                            If .flags.jugando_captura_timer = 0 Then
                                Call enviarUsuarioBase(participante.PlayerIndex)
                            End If
                        End If
                    End If
                End With
            End If
        Next participante
        If Not estaEnBandera(1) Then
            contadorBandera(1) = 0
        End If
        If Not estaEnBandera(2) Then
            contadorBandera(2) = 0
        End If
    End If
    Exit Sub
PasarSegundo_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.PasarSegundo", Erl)
End Sub
Private Function sortParticipantes() As Collection
    Dim i     As Integer
    Dim e     As Integer
    Dim UI    As Integer
    Dim added As Boolean
    Set sortParticipantes = New Collection
    For i = 1 To participantes.count
        added = False
        Dim participante As clsCapturaParticipante
        Set participante = participantes.Item(i)
        If participante.IsValid Then
            For e = 1 To sortParticipantes.count
                UI = participante.PlayerIndex
                If UserList(UI).Stats.ELV > UserList(sortParticipantes.Item(e).PlayerIndex).Stats.ELV Then
                    Call sortParticipantes.Add(participante, CStr(UI), e)
                    added = True
                    Exit For
                End If
            Next e
            If Not added Then
                Call sortParticipantes.Add(participante, CStr(participante.PlayerIndex))
            End If
        End If
    Next i
End Function

Private Sub iniciarCaptura()
    On Error GoTo iniciarCaptura_Err
    Dim team                As Byte
    Dim counter             As Byte
    Dim participante        As clsCapturaParticipante
    Dim sortedParticipantes As Collection
    tiempo_espera = 0
    Call RemoveInvalidPlayers
    'Si quedo un numero impar, sale el ultimo anotado con su oro devuelto
    If participantes.count Mod 2 <> 0 Then
        Call RemoveLastPlayerWithRefund
    End If
    If participantes.count < min_participantes Then
        Call finalizarCaptura(e_CancelarCaptura.FaltaJugadoresInscripcion)
        Exit Sub
    End If
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EVENTO_CAPTURA_BANDERA_INICIADO, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1714
    Set sortedParticipantes = sortParticipantes()
    team = 1
    counter = 1
    'Armamos los equipos segun level para que sea lo mas parejo.
    For Each participante In sortedParticipantes
        If participante.IsValid Then
            participante.team = team
            UserList(participante.PlayerIndex).flags.CurrentTeam = team
            UserList(participante.PlayerIndex).flags.tiene_bandera = 0
            Call SendData(SendTarget.ToAll, participante.PlayerIndex, PrepareMessageUpdateFlag(UserList(participante.PlayerIndex).flags.tiene_bandera, UserList( _
                    participante.PlayerIndex).Char.charindex))
            Call WriteLocaleMsg(participante.PlayerIndex, MSG_TOCADO_PARTICIPAR_EQUIPO_DEBERAS_PROTEGER_COMPANEROS_EQUIPO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, colorEquipo(participante.team)) ' Msg1845
            counter = counter + 1
            If counter = 2 Then
                team = IIf(team = 1, 2, 1)
                counter = 0
            End If
        End If
    Next participante
    Call iniciarRonda
    Exit Sub
iniciarCaptura_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.iniciarCaptura", Erl)
End Sub

Private Sub RemoveInvalidPlayers()
    On Error GoTo RemoveInvalidPlayers_Err
    Dim i As Integer
    'De atras para adelante porque se quitan elementos de la coleccion
    For i = participantes.count To 1 Step -1
        If Not participantes.item(i).IsValid Then
            Call participantes.Remove(i)
        End If
    Next i
    Exit Sub
RemoveInvalidPlayers_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.RemoveInvalidPlayers", Erl)
End Sub

Private Sub RemoveLastPlayerWithRefund()
    On Error GoTo RemoveLastPlayerWithRefund_Err
    Dim participante As clsCapturaParticipante
    Set participante = participantes.item(participantes.count)
    Call RefundPlayer(participante.PlayerIndex)
    Call WriteLocaleMsg(participante.PlayerIndex, MSG_CAPTURE_REMOVED_ODD_PLAYER, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
    Call eliminarParticipante(participante)
    Exit Sub
RemoveLastPlayerWithRefund_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.RemoveLastPlayerWithRefund", Erl)
End Sub

Private Sub RefundPlayer(ByVal UserIndex As Integer)
    On Error GoTo RefundPlayer_Err
    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + precio
    Call WriteUpdateGold(UserIndex)
    Exit Sub
RefundPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.RefundPlayer", Erl)
End Sub

Private Sub RefundAllPlayers()
    On Error GoTo RefundAllPlayers_Err
    Dim participante As clsCapturaParticipante
    For Each participante In participantes
        If participante.IsValid Then
            Call RefundPlayer(participante.PlayerIndex)
        End If
    Next participante
    Exit Sub
RefundAllPlayers_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.RefundAllPlayers", Erl)
End Sub

Public Sub muereUsuario(ByVal UserIndex As Integer)
    With UserList(UserIndex)
        If .flags.CurrentTeam <= 0 Then
            Exit Sub
        End If
        Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EQUIPO_MUERTO_BATALLA, .name & "¬" & colorEquipo(.flags.CurrentTeam), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1715=Eventos» ¬1 del equipo ¬2 ha muerto en batalla.
        Call tirarBandera(UserIndex)
        .flags.jugando_captura_muertes = .flags.jugando_captura_muertes + 1
        .flags.jugando_captura_timer = .flags.jugando_captura_muertes * CAPTURA_TIEMPO_POR_MUERTE + CAPTURA_TIEMPO_MUERTE
        Call WriteLocaleMsg(UserIndex, MSG_VOLVERAS_BASE_SEGUNDOS, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, .flags.jugando_captura_timer) ' Msg1846=Volverás a tu base en ¬1 segundos.
        Call enviarUsuarioSala(UserIndex)
        Call ResucitarOCurar(UserIndex)
    End With
End Sub

Public Function tomaBandera(ByVal UserIndex As Integer, ByVal ObjIndex As Integer) As Boolean
    With UserList(UserIndex)
        Dim banderaTeam As Byte
        If ObjIndex = OBJ_CAPTURA_BANDERA_1 Then
            banderaTeam = 1
        ElseIf ObjIndex = OBJ_CAPTURA_BANDERA_2 Then
            banderaTeam = 2
        Else
            tomaBandera = True
            Exit Function
        End If
        If banderaTeam = .flags.CurrentTeam Then
            If .pos.x = xEquipo(banderaTeam) And .pos.y = yEquipo(banderaTeam) Then
                tomaBandera = False
                Exit Function
            End If
        End If
        'Si toma la bandera del equipo contrario
        If UserList(UserIndex).flags.CurrentTeam <> banderaTeam Then
            UserList(UserIndex).flags.tiene_bandera = banderaTeam
            Call SendData(SendTarget.ToAll, UserIndex, PrepareMessageUpdateFlag(UserList(UserIndex).flags.tiene_bandera, UserList(UserIndex).Char.charindex))
        Else
            UserList(UserIndex).flags.tiene_bandera = 0
            Call SendData(SendTarget.ToAll, UserIndex, PrepareMessageUpdateFlag(UserList(UserIndex).flags.tiene_bandera, UserList(UserIndex).Char.charindex))
        End If
        tomaBandera = True
    End With
End Function

Public Sub quitarBandera(ByVal UserIndex As Integer, ByVal ObjIndex As Integer)
    With UserList(UserIndex)
        Dim banderaTeam As Byte
        If ObjIndex = OBJ_CAPTURA_BANDERA_1 Then
            banderaTeam = 1
        ElseIf ObjIndex = OBJ_CAPTURA_BANDERA_2 Then
            banderaTeam = 2
        Else
            Exit Sub
        End If
        If banderaTeam <> .flags.CurrentTeam Then
            Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_ATENCION_EQUIPO_TOMADO_BANDERA_EQUIPO, .name & "¬" & colorEquipo(.flags.CurrentTeam) & "¬" & colorEquipo(banderaTeam), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1716=Eventos» ¡Atención! ¬1 del equipo ¬2 ha tomado la bandera del equipo ¬3.
            UserList(UserIndex).flags.tiene_bandera = banderaTeam
        Else
            UserList(UserIndex).flags.tiene_bandera = 0
            Call SendData(SendTarget.ToAll, UserIndex, PrepareMessageUpdateFlag(0, UserList(UserIndex).Char.charindex))
            Call QuitarObjetos(ObjIndex, 1, UserIndex)
            Call restaurarBandera(banderaTeam)
            Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_ATENCION_BANDERA_EQUIPO_SIDO_RECUPERADA, colorEquipo(banderaTeam), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1717=Eventos» ¡Atención! La bandera del equipo ¬1 ha sido recuperada.
        End If
    End With
End Sub

Public Sub tiraBandera(ByVal UserIndex As Integer, ByVal ObjIndex As Integer)
    'El usuario tira la bandera
    With UserList(UserIndex)
        Dim team As Byte
        If ObjIndex = OBJ_CAPTURA_BANDERA_1 Then
            team = 1
        ElseIf ObjIndex = OBJ_CAPTURA_BANDERA_2 Then
            team = 2
        Else
            Exit Sub
        End If
        contadorBandera(team) = 0
        UserList(UserIndex).flags.tiene_bandera = 0
        Call SendData(SendTarget.ToAll, UserIndex, PrepareMessageUpdateFlag(UserList(UserIndex).flags.tiene_bandera, UserList(UserIndex).Char.charindex))
        Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_ATENCION_BANDERA_EQUIPO_ENCUENTRA, colorEquipo(team) & "¬" & .pos.Map & "," & .pos.x & "," & .pos.y, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1718=Eventos» ¡Atención! la bandera del equipo ¬1 se encuentra en (¬2,¬3,¬4)
    End With
End Sub

Public Sub tirarBandera(ByVal UserIndex As Integer)
    'Verificamos si tiene la bandera
    Dim team       As Byte
    Dim objBandera As Integer
    With UserList(UserIndex)
        team = .flags.CurrentTeam
        If team = 0 Then
            Exit Sub
        ElseIf team = 1 Then
            objBandera = OBJ_CAPTURA_BANDERA_2
        ElseIf team = 2 Then
            objBandera = OBJ_CAPTURA_BANDERA_1
        End If
        If TieneObjetos(objBandera, 1, UserIndex) Then
            UserList(UserIndex).flags.tiene_bandera = 0
            Call SendData(SendTarget.ToAll, UserIndex, PrepareMessageUpdateFlag(0, UserList(UserIndex).Char.charindex))
            Call QuitarObjetos(objBandera, 1, UserIndex)
            If Estado = EnJuego Then
                Dim MiObj As t_Obj
                MiObj.amount = 1
                MiObj.ObjIndex = objBandera
                Call TirarItemAlPiso(.pos, MiObj, False)
                Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_ATENCION_BANDERA_EQUIPO_ENCUENTRA_1719, colorEquipo(team) & "¬" & .pos.Map & "," & .pos.x & "," & .pos.y, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1719=Eventos» ¡Atención! la bandera del equipo ¬1 se encuentra en (¬2,¬3,¬4)
            End If
        End If
    End With
End Sub

Private Sub enviarUsuarioBase(ByVal UserIndex As Integer)
    Dim pos_map As Integer
    Dim pos_X   As Byte
    Dim pos_Y   As Byte
    If UserList(UserIndex).flags.CurrentTeam = 1 Then
        pos_map = MAP_TEAM_1
        pos_X = X_TEAM_1
        pos_Y = Y_TEAM_1
    ElseIf UserList(UserIndex).flags.CurrentTeam = 2 Then
        pos_map = MAP_TEAM_2
        pos_X = X_TEAM_2
        pos_Y = Y_TEAM_2
    Else
        Exit Sub
    End If
    Call FindLegalPos(UserIndex, pos_map, pos_X, pos_Y)
    Call WarpUserChar(UserIndex, pos_map, pos_X, pos_Y, True)
End Sub

Private Sub enviarUsuarioSala(ByVal UserIndex As Integer)
    Dim pos_X As Byte, pos_Y As Byte
    pos_X = RandomNumber(MIN_SALA_ESPERA_X, MAX_SALA_ESPERA_X)
    pos_Y = RandomNumber(MIN_SALA_ESPERA_Y, MAX_SALA_ESPERA_Y)
    'No.
    Call FindLegalPos(UserIndex, MAP_SALA_ESPERA, pos_X, pos_Y)
    Call WarpUserChar(UserIndex, MAP_SALA_ESPERA, pos_X, pos_Y, True)
End Sub

Private Sub iniciarRonda()
    On Error GoTo iniciarRonda_Err
    Estado = IniciaRonda
    ronda_actual = ronda_actual + 1
    If ronda_actual = 1 Then
        tiempo_ronda = CAPTURA_TIEMPO_INICIO_PRIMERA_RONDA
    Else
        tiempo_ronda = CAPTURA_TIEMPO_INICIO_RONDA
    End If
    Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_RONDA_DARA_COMIENZO_SEGUNDOS, ronda_actual & "¬" & tiempo_ronda, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1720=Eventos» La ronda ¬1 dará comienzo en ¬2 segundos.
    Dim participante As clsCapturaParticipante
    For Each participante In participantes
        If participante.IsValid Then
            Call SendData(SendTarget.ToAll, participante.PlayerIndex, PrepareMessageUpdateFlag(0, UserList(participante.PlayerIndex).Char.charindex))
            UserList(participante.PlayerIndex).flags.jugando_captura_muertes = 0
            UserList(participante.PlayerIndex).flags.jugando_captura_timer = 0
            Call tirarBandera(participante.PlayerIndex)
            Call enviarUsuarioSala(participante.PlayerIndex)
        End If
    Next participante
    'Limpiamos banderas que hayan quedado tiradas y las ponemos de nuevo en su base
    Call ClearMap(MAP_TEAM_1)
    Call ClearMap(MAP_TEAM_2)
    Call restaurarBandera(1)
    Call restaurarBandera(2)
    Exit Sub
iniciarRonda_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.iniciarRonda", Erl)
End Sub

Private Sub restaurarBandera(ByVal team As Byte)
    Dim MiObj As t_Obj
    Dim MiPos As t_WorldPos
    MiObj.amount = 1
    MiObj.ObjIndex = objEquipo(team)
    MiPos.Map = mapaEquipo(team)
    MiPos.x = xEquipo(team)
    MiPos.y = yEquipo(team)
    If MapData(MiPos.x, MiPos.y, MiPos.Map).ObjInfo.amount <= 0 Then
        Call TirarItemAlPiso(MiPos, MiObj, False)
    End If
End Sub

Private Sub finalizarCaptura(ByVal team As Integer)
    On Error GoTo finalizarCaptura_Err
    Dim participante As clsCapturaParticipante
    Dim recompensa   As Long
    Dim i            As Integer
    Estado = Finalizado
    If team = e_CancelarCaptura.FaltaJugadoresInscripcion Or team = e_CancelarCaptura.CanceladoAbruto Then
        If team = e_CancelarCaptura.FaltaJugadoresInscripcion Then
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_CANCELADO_EVENTO_CAPTURA_BANDERA_FALTA_PARTICIPANTES, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1684
        Else
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EVENTO_SIDO_CANCELADO, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1738
        End If
        Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EVENTO_CAPTURA_BANDERA_SIDO_CANCELADO_DEVUELTO, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1685
        Call RefundAllPlayers
    Else
        'La recompensa para cada ganador es su inscripcion de vuelta + la inscripcion de un perdedor
        recompensa = precio * 2
        For Each participante In participantes
            If participante.IsValid Then
                If participante.team = team Then
                    UserList(participante.PlayerIndex).Stats.GLD = UserList(participante.PlayerIndex).Stats.GLD + recompensa
                    Call WriteUpdateGold(participante.PlayerIndex)
                    Call WriteLocaleMsg(participante.PlayerIndex, MSG_HAS_RECUPERADO_INSCRIPCION_GANADO_MONEDAS_ORO_ADICIONALES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(precio)) ' Msg1847
                End If
            End If
        Next participante
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EVENTO_CAPTURA_BANDERA_TERMINADO_GANADOR_EQUIPO, colorEquipo(team), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1687
    End If
    'De atras para adelante: eliminarParticipante quita elementos de la coleccion
    For i = participantes.count To 1 Step -1
        Call eliminarParticipante(participantes.item(i))
    Next i
    Call ClearMap(MAP_TEAM_1)
    Call ClearMap(MAP_TEAM_2)
    Exit Sub
finalizarCaptura_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.finalizarCaptura", Erl)
End Sub

Public Sub CancelByAdmin()
    On Error GoTo CancelByAdmin_Err
    If Estado = Finalizado Then
        Exit Sub
    End If
    Call finalizarCaptura(e_CancelarCaptura.CanceladoAbruto)
    Exit Sub
CancelByAdmin_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.CancelByAdmin", Erl)
End Sub

Public Function IsFinished() As Boolean
    IsFinished = (Estado = Finalizado)
End Function

Public Sub finalizarRonda(ByVal team As Byte)
    Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EQUIPO_GANADO_RONDA, colorEquipo(team) & "¬" & ronda_actual, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1725=Eventos» ¡El equipo ¬1 ha ganado la ronda ¬2!
    'El sonido de fundar clan para hacerlo mas magestuoso, mirar si hay un sonido mejor
    Call SendData(SendTarget.ToJugadoresCaptura, 0, PrepareMessagePlayWave(44, NO_3D_SOUND, NO_3D_SOUND))
    contadorBandera(1) = 0
    contadorBandera(2) = 0
    rondasGanadas(team) = rondasGanadas(team) + 1
    Dim rondasParaGanar As Integer
    rondasParaGanar = (cantidad_rondas \ 2) + 1  ' División entera + 1 (ejemplo: en mejor de 3, necesitas 2 victorias)
    If rondasGanadas(team) >= rondasParaGanar Then  ' Si un equipo alcanza las rondas necesarias
        Call finalizarCaptura(CInt(team))
    Else
        Call iniciarRonda
    End If
End Sub

Public Sub inicializar(ByVal MaxParticipantes As Long, ByVal MinParticipantes As Long, ByVal CantidadRondas As Byte, ByVal NivelMinimo As Byte, ByVal NivelMaximo As Byte, ByVal precio_ As Long)
    On Error GoTo inicializar_Err
    If MaxParticipantes < CAPTURA_MIN_JUGADORES Then
        MaxParticipantes = CAPTURA_MIN_JUGADORES
    End If
    'Los equipos son parejos: el cupo maximo tiene que ser par
    If MaxParticipantes Mod 2 <> 0 Then
        MaxParticipantes = MaxParticipantes - 1
    End If
    If MinParticipantes < CAPTURA_MIN_JUGADORES Then
        MinParticipantes = CAPTURA_MIN_JUGADORES
    End If
    If MinParticipantes > MaxParticipantes Then
        MinParticipantes = MaxParticipantes
    End If
    'Agregar random en comando para que no lo macreen rr-magax
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_INICIADO_CAPTURA_BANDERA_PARTICIPANTES_PRECIO_INSCRIPCION, MaxParticipantes & "¬" & PonerPuntos(precio_) & "¬" & NivelMinimo & "¬" & NivelMaximo, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1688
    max_participantes = MaxParticipantes
    min_participantes = MinParticipantes
    cantidad_rondas = CantidadRondas
    nivel_minimo = NivelMinimo
    nivel_maximo = NivelMaximo
    tiempo_espera = CAPTURA_TIEMPO_ESPERA
    precio = precio_
    Estado = Inscripcion
    Exit Sub
inicializar_Err:
    Call TraceError(Err.Number, Err.Description, "clsCaptura.inicializar", Erl)
End Sub

Public Sub inscribirse(ByVal UserIndex As Integer)
    'Validaciones al inscribirse
    With UserList(UserIndex)
        If Estado <> Inscripcion Then
            'Msg925= Ya se ha cerrado la inscripción para el evento.
            Call WriteLocaleMsg(UserIndex, MSG_HA_CERRADO_INSCRIPCION_EVENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .Stats.GLD < precio Then
            'Msg926= No tienes oro suficiente para ingresar al evento.
            Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ORO_SUFICIENTE_INGRESAR_EVENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.EnReto Then
            'Msg1974= Ya te encuentras en un reto.
            Call WriteLocaleMsg(UserIndex, MSG_ENCUENTRAS_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
            Exit Sub
        End If
        If .flags.jugando_captura = 1 Then
            'Msg927= Ya estás anotado en el evento.
            Call WriteLocaleMsg(UserIndex, MSG_ANOTADO_EVENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        'Nivel
        If .Stats.ELV < nivel_minimo Then
            Call WriteLocaleMsg(UserIndex, MSG_INGRESAR_EVENTO_DEBERAS_SER_NIVEL, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, nivel_minimo) ' Msg1848=Para ingresar al evento deberás ser al menos nivel ¬1.
            Exit Sub
        End If
        If .Stats.ELV > nivel_maximo Then
            Call WriteLocaleMsg(UserIndex, MSG_INGRESAR_EVENTO_NIVEL_NO_PUEDE_SER_MAYOR, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, nivel_maximo) ' Msg1849=Para ingresar al evento tu nivel no puede ser mayor a ¬1.
            Exit Sub
        End If
        'Zona segura
        If MapInfo(.pos.Map).Seguro = 0 Then
            'Msg928= Solamente podrás ingresar al evento en zona segura.
            Call WriteLocaleMsg(UserIndex, MSG_SOLAMENTE_PODRAS_INGRESAR_EVENTO_ZONA_SEGURA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        'cupos completos
        If participantes.count >= max_participantes Then
            'Msg929= Los cupos ya están completos.
            Call WriteLocaleMsg(UserIndex, MSG_CUPOS_ESTAN_COMPLETOS, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        'que no esté en carcel
        If .Counters.Pena > 0 Then
            'Msg930= No puedes anotarte al evento mientras estás encarcelado.
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_ANOTARTE_EVENTO_MIENTRAS_ENCARCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        'que no esté muerto
        If .flags.Muerto = 1 Then
            'Msg931= No puedes anotarte a un evento estando muerto.
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_ANOTARTE_EVENTO_ESTANDO_MUERTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        'que no esté comerciando
        If .flags.Comerciando Then
            'Msg932= No puedes ingresar al evento mientras estás comerciando.
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_INGRESAR_EVENTO_MIENTRAS_COMERCIANDO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.Montado = 1 Then
            'Msg933= No puedes ingresar al evento estando montado.
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_INGRESAR_EVENTO_ESTANDO_MONTADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.Navegando = 1 Then
            'Msg934= No puedes ingresar al evento mientras estás navegando.
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_INGRESAR_EVENTO_MIENTRAS_NAVEGANDO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        Dim participante As clsCapturaParticipante
        Set participante = New clsCapturaParticipante
        Call participante.SetPlayer(UserIndex)
        participante.LastPosMap = UserList(UserIndex).pos.Map
        participante.LastPosX = UserList(UserIndex).pos.x
        participante.LastPosY = UserList(UserIndex).pos.y
        Call participantes.Add(participante, CStr(UserIndex))
        UserList(UserIndex).flags.jugando_captura = 1
        UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - precio
        Call WriteUpdateGold(UserIndex)
        Call enviarUsuarioSala(UserIndex)
        If participantes.count >= max_participantes Then
            Call iniciarCaptura
        End If
    End With
End Sub
