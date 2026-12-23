Attribute VB_Name = "ModTorneos"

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
'
Public Enum e_TournamentFightState
    TournamentFightPending
    TournamentFightInProgress
    TournamentFightDone
End Enum

Public Type t_TournamentEntry
    player      As t_UserReference
    PlayerName  As String
    OriginalPos As t_WorldPos
    WaitSpot    As Integer
    Eliminated  As Boolean
End Type

Public Type t_Torneo
    HayTorneoaActivo As Boolean
    NivelMinimo As Byte
    NivelMaximo As Byte
    cupos As Byte
    costo As Long
    mago As Byte
    clerigo As Byte
    guerrero As Byte
    asesino As Byte
    bardo As Byte
    druida As Byte
    Paladin As Byte
    cazador As Byte
    Trabajador As Byte
    Pirata As Byte
    Ladron As Byte
    Bandido As Byte
    ClasesTexto As String
    participantes As Byte
    Entries() As t_TournamentEntry
    nombre As String
    reglas As String
    IsStarted As Boolean
    teamSize As Byte
    roundsPerFight As Byte
    TotalCollected As Long
    BracketSize As Integer
    Bracket() As Integer
    FightState() As e_TournamentFightState
    NextBracket() As Integer
    FightsDone As Integer
End Type

Public Torneo        As t_Torneo
Public MensajeTorneo As String
Private Const LIST_SEPARATOR               As String = ", "
Private Const TOURNAMENT_PRIZE_TAX_DEFAULT As Single = 0.1
Private Const POSITION_FIELD_SEPARATOR     As String = "-"
Private Const POSITION_FIELD_COUNT         As Integer = 3
Public Const TOURNAMENT_MIN_PARTICIPANTS   As Byte = 4
Public Const TOURNAMENT_DEFAULT_TEAM_SIZE  As Byte = 1
Public Const TOURNAMENT_DEFAULT_ROUNDS     As Byte = 1
Public Const TOURNAMENT_MAX_COST           As Long = 1000000
Private Const TOURNAMENT_FINAL_SLOTS       As Integer = 2
Private Const TOURNAMENT_MAX_ROUNDS        As Byte = 5

' Cuadros de la zona de espera (Torneos.dat, [TorneoEspera])
Private TournamentWaitSpots()   As t_WorldPos
Private TournamentWaitSpotCount As Integer
' Parte de lo recaudado que se quema; el resto va al campeón (Torneos.dat, [Premio])
Private TournamentPrizeTax      As Single

Public Sub IniciarTorneo()
    On Error GoTo IniciarTorneo_Err
    Dim i          As Long
    Dim inscriptos As Byte
    inscriptos = 0
    Torneo.ClasesTexto = BuildTournamentClassesText(True)
    If Not Torneo.HayTorneoaActivo Then
        ReDim Torneo.Entries(1 To Torneo.cupos)
        Torneo.HayTorneoaActivo = True
    Else
        For i = 1 To Torneo.cupos
            If IsValidUserRef(Torneo.Entries(i).player) Then
                inscriptos = inscriptos + 1
            End If
        Next i
    End If
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTO_ABIERTAS_INSCRIPCIONES_CARACTERISTICAS_NIVEL_ENTRE_INSCRIPTOS, Torneo.nombre & "¬" & Torneo.NivelMinimo & "¬" & Torneo.NivelMaximo & "¬" & inscriptos & "¬" & Torneo.cupos _
            & "¬" & PonerPuntos(Torneo.costo) & "¬" & Torneo.reglas, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1674=Evento> Están abiertas las inscripciones para: ¬1: características: Nivel entre: ¬2/¬3. Inscriptos: ¬4/¬5. Precio de inscripción: ¬6 monedas de oro. Reglas: ¬7.
    ' Solo se anuncian las clases que quedaron afuera, si hay alguna
    Dim excludedClasses As String
    excludedClasses = BuildTournamentClassesText(False)
    If LenB(excludedClasses) > 0 Then
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_EXCLUDED_CLASSES, excludedClasses, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    End If
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_HOW_TO_JOIN, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    Exit Sub
IniciarTorneo_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.IniciarTorneo", Erl)
End Sub

Private Function BuildTournamentClassesText(ByVal ListAllowed As Boolean) As String
    On Error GoTo BuildTournamentClassesText_Err
    Dim classesText As String
    ' ListAllowed = True: clases permitidas. False: clases excluidas
    Call AppendTournamentClass(ClassesText, "Mago", Torneo.mago > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Druida", Torneo.druida > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Bardo", Torneo.bardo > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Clerigo", Torneo.clerigo > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Paladin", Torneo.Paladin > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Asesino", Torneo.asesino > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Bandido", Torneo.Bandido > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Cazador", Torneo.cazador > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Guerrero", Torneo.guerrero > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Trabajador", Torneo.Trabajador > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Pirata", Torneo.Pirata > 0, ListAllowed)
    Call AppendTournamentClass(ClassesText, "Ladron", Torneo.Ladron > 0, ListAllowed)
    BuildTournamentClassesText = classesText
    Exit Function
BuildTournamentClassesText_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.BuildTournamentClassesText", Erl)
End Function

Private Sub AppendTournamentClass(ByRef ClassesText As String, ByVal ClassName As String, ByVal IsAllowed As Boolean, ByVal ListAllowed As Boolean)
    On Error GoTo AppendTournamentClass_Err
    If IsAllowed <> ListAllowed Then Exit Sub
    If LenB(ClassesText) > 0 Then ClassesText = ClassesText & LIST_SEPARATOR
    ClassesText = ClassesText & ClassName
    Exit Sub
AppendTournamentClass_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.AppendTournamentClass", Erl)
End Sub

Public Sub ParticiparTorneo(ByVal UserIndex As Integer)
    On Error GoTo ParticiparTorneo_Err
    Dim IndexVacio As Byte
    With UserList(UserIndex)
        If (Not Torneo.HayTorneoaActivo) Or Torneo.IsStarted Then
            Call WriteLocaleMsg(UserIndex, MSG_HA_CERRADO_INSCRIPCION_EVENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.EnTorneo Then
            Call WriteLocaleMsg(UserIndex, MSG_ANOTADO_EVENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.EnReto Then
            Call WriteLocaleMsg(UserIndex, MSG_ENCUENTRAS_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
            Exit Sub
        End If
        If .flags.EnConsulta Or .flags.jugando_captura = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_TOURNAMENT_IN_OTHER_EVENT, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .Stats.GLD < Torneo.costo Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ORO_SUFICIENTE_INGRESAR_EVENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .Stats.ELV < Torneo.NivelMinimo Then
            Call WriteLocaleMsg(UserIndex, MSG_INGRESAR_EVENTO_DEBERAS_SER_NIVEL, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, Torneo.NivelMinimo)
            Exit Sub
        End If
        If .Stats.ELV > Torneo.NivelMaximo Then
            Call WriteLocaleMsg(UserIndex, MSG_INGRESAR_EVENTO_NIVEL_NO_PUEDE_SER_MAYOR, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, Torneo.NivelMaximo)
            Exit Sub
        End If
        If Not IsClassAllowedInTournament(.clase) Then
            Call WriteLocaleMsg(UserIndex, MSG_CLASS_CANNOT_PARTICIPATE, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If MapInfo(.pos.map).Seguro = 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_SOLAMENTE_PODRAS_INGRESAR_EVENTO_ZONA_SEGURA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .Counters.Pena > 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_ANOTARTE_EVENTO_MIENTRAS_ENCARCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.Muerto = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_ANOTARTE_EVENTO_ESTANDO_MUERTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.Comerciando Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_INGRESAR_EVENTO_MIENTRAS_COMERCIANDO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.Montado = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_INGRESAR_EVENTO_ESTANDO_MONTADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If .flags.Navegando = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_INGRESAR_EVENTO_MIENTRAS_NAVEGANDO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        IndexVacio = BuscarIndexFreeTorneo()
        If IndexVacio = 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_CUPOS_ESTAN_COMPLETOS, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        Call SetUserRef(Torneo.Entries(IndexVacio).player, UserIndex)
        Torneo.Entries(IndexVacio).PlayerName = .Name
        Torneo.Entries(IndexVacio).Eliminated = False
        Torneo.participantes = Torneo.participantes + 1
        .flags.EnTorneo = True
        .Stats.GLD = .Stats.GLD - Torneo.costo
        Call WriteUpdateGold(UserIndex)
        Call WriteLocaleMsg(UserIndex, MSG_ALREADY_REGISTERED_IN_TOURNAMENT, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_PLAYER_JOINED, .name & Chr$(172) & (Torneo.cupos - Torneo.participantes) & Chr$(172) & Torneo.participantes & Chr$(172) & Torneo.cupos, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        If Torneo.participantes >= Torneo.cupos Then
            Call ComenzarTorneoOk
        End If
    End With
    Exit Sub
ParticiparTorneo_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ParticiparTorneo", Erl)
End Sub

Private Function IsClassAllowedInTournament(ByVal userClass As e_Class) As Boolean
    On Error GoTo IsClassAllowedInTournament_Err
    Select Case userClass
        Case e_Class.Mage
            IsClassAllowedInTournament = Torneo.mago > 0
        Case e_Class.Druid
            IsClassAllowedInTournament = Torneo.druida > 0
        Case e_Class.Bard
            IsClassAllowedInTournament = Torneo.bardo > 0
        Case e_Class.Cleric
            IsClassAllowedInTournament = Torneo.clerigo > 0
        Case e_Class.Paladin
            IsClassAllowedInTournament = Torneo.Paladin > 0
        Case e_Class.Assasin
            IsClassAllowedInTournament = Torneo.asesino > 0
        Case e_Class.Bandit
            IsClassAllowedInTournament = Torneo.Bandido > 0
        Case e_Class.Hunter
            IsClassAllowedInTournament = Torneo.cazador > 0
        Case e_Class.Warrior
            IsClassAllowedInTournament = Torneo.guerrero > 0
        Case e_Class.Trabajador
            IsClassAllowedInTournament = Torneo.Trabajador > 0
        Case e_Class.Pirat
            IsClassAllowedInTournament = Torneo.Pirata > 0
        Case e_Class.Thief
            IsClassAllowedInTournament = Torneo.Ladron > 0
    End Select
    Exit Function
IsClassAllowedInTournament_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.IsClassAllowedInTournament", Erl)
End Function

Public Function BuscarIndexFreeTorneo() As Byte
    On Error GoTo BuscarIndexFreeTorneo_Err
    Dim i As Byte
    For i = 1 To Torneo.cupos
        If Not IsValidUserRef(Torneo.Entries(i).player) Then
            BuscarIndexFreeTorneo = i
            Exit For
        End If
    Next i
    Exit Function
BuscarIndexFreeTorneo_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.BuscarIndexFreeTorneo", Erl)
End Function

Public Sub BorrarIndexInTorneo(ByVal Index As Integer)
    On Error GoTo BorrarIndexInTorneo_Err
    Dim i As Long
    For i = 1 To Torneo.cupos
        If IsValidUserRef(Torneo.Entries(i).player) Then
            If Torneo.Entries(i).player.ArrayIndex = Index Then
                Call SetUserRef(Torneo.Entries(i).player, 0)
                If Not Torneo.IsStarted Then
                    ' Antes de comenzar: el cupo queda libre y pierde el oro
                    Torneo.Entries(i).PlayerName = vbNullString
                    Torneo.participantes = Torneo.participantes - 1
                    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_PARTICIPANT_LEFT_SLOT_FREE, UserList(Index).Name & Chr$(172) & Torneo.participantes & Chr$(172) & Torneo.cupos, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
                End If
                If Torneo.IsStarted Then
                    ' Se desconectó esperando: queda descalificado y su rival pasa sin pelear al armarse el cruce
                    Torneo.Entries(i).Eliminated = True
                    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_DISQUALIFIED, Torneo.Entries(i).PlayerName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
                End If
                Exit For
            End If
        End If
    Next i
    Exit Sub
BorrarIndexInTorneo_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.BorrarIndexInTorneo", Erl)
End Sub

Public Sub ComenzarTorneoOk()
    On Error GoTo ComenzarTorneoOk_Err
    Dim EntryOrder()  As Integer
    Dim playerCount   As Integer
    Dim slotIndex     As Integer
    Dim pairCount     As Integer
    Dim PairIndex     As Integer
    Dim nombres       As String
    If Not Torneo.HayTorneoaActivo Or Torneo.IsStarted Then Exit Sub
    ' Inscriptos que siguen conectados
    ReDim EntryOrder(1 To Torneo.cupos)
    For slotIndex = 1 To Torneo.cupos
        If IsValidUserRef(Torneo.Entries(slotIndex).player) Then
            playerCount = playerCount + 1
            EntryOrder(playerCount) = slotIndex
        End If
    Next
    If playerCount < TOURNAMENT_MIN_PARTICIPANTS Then Exit Sub
    Torneo.IsStarted = True
    Torneo.TotalCollected = Torneo.costo * playerCount
    ' El orden de inscripción no define nada: se mezcla antes de armar el cuadro
    Call ShuffleEntryOrder(EntryOrder, playerCount)
    Torneo.BracketSize = GetBracketSize(playerCount)
    ReDim Torneo.Bracket(1 To Torneo.BracketSize)
    pairCount = Torneo.BracketSize \ 2
    ' Primero un inscripto por cruce; los que sobran completan cruces. Un cruce sin segundo pasa sin pelear
    For PairIndex = 1 To pairCount
        Torneo.Bracket(PairIndex * 2 - 1) = EntryOrder(PairIndex)
        If pairCount + PairIndex <= playerCount Then
            Torneo.Bracket(PairIndex * 2) = EntryOrder(pairCount + PairIndex)
        End If
    Next
    ' Cada uno a su cuadro de espera, según su lugar en el cuadro: los rivales quedan en cuadros vecinos
    For slotIndex = 1 To Torneo.BracketSize
        If Torneo.Bracket(slotIndex) > 0 Then
            Call MovePlayerToWaitSpot(Torneo.Bracket(slotIndex), slotIndex, True)
            nombres = nombres & Torneo.Entries(Torneo.Bracket(slotIndex)).PlayerName & LIST_SEPARATOR
        End If
    Next
    If Len(nombres) > 0 Then nombres = Left$(nombres, Len(nombres) - Len(LIST_SEPARATOR))
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTO_ELEGIDOS_PARTICIPAR_DAMOS_INICIO_EVENTO, nombres, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    Call StartTournamentRound
    Exit Sub
ComenzarTorneoOk_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ComenzarTorneoOk", Erl)
End Sub

Public Sub ResetearTorneo()
    On Error GoTo ResetearTorneo_Err
    Dim i                As Long
    Dim participantIndex As Integer
    Dim destX            As Byte
    Dim destY            As Byte
    If Not Torneo.HayTorneoaActivo Then Exit Sub
    ' Primero se cortan los combates en curso, sin avisar al torneo
    If Torneo.IsStarted Then
        Call CancelTournamentFights
    End If
    ' Cancelación: a todos los que siguen conectados se les devuelve la inscripción, eliminados incluidos
    For i = 1 To Torneo.cupos
        With Torneo.Entries(i)
            If IsValidUserRef(.player) Then
                participantIndex = .player.ArrayIndex
                UserList(participantIndex).flags.EnTorneo = False
                UserList(participantIndex).Stats.GLD = UserList(participantIndex).Stats.GLD + Torneo.costo
                Call WriteUpdateGold(participantIndex)
                ' Si ya estaba en la zona de espera, vuelve a donde estaba antes del torneo
                If Torneo.IsStarted And Not .Eliminated And .OriginalPos.Map > 0 Then
                    destX = .OriginalPos.x
                    destY = .OriginalPos.y
                    Call FindLegalPos(participantIndex, .OriginalPos.Map, destX, destY)
                    Call WarpUserChar(participantIndex, .OriginalPos.Map, destX, destY, True)
                End If
            End If
        End With
    Next i
    Call ClearTournamentState
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_CANCELLED_BY_ADMIN, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    Exit Sub
ResetearTorneo_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ResetearTorneo", Erl)
End Sub

Private Sub ClearTournamentState()
    On Error GoTo ClearTournamentState_Err
    Torneo.HayTorneoaActivo = False
    Torneo.IsStarted = False
    Torneo.NivelMinimo = 0
    Torneo.NivelMaximo = 0
    Torneo.cupos = 0
    Torneo.costo = 0
    Torneo.mago = 0
    Torneo.clerigo = 0
    Torneo.guerrero = 0
    Torneo.asesino = 0
    Torneo.bardo = 0
    Torneo.druida = 0
    Torneo.Paladin = 0
    Torneo.cazador = 0
    Torneo.Trabajador = 0
    Torneo.Pirata = 0
    Torneo.Ladron = 0
    Torneo.Bandido = 0
    Torneo.ClasesTexto = vbNullString
    Torneo.nombre = vbNullString
    Torneo.reglas = vbNullString
    Torneo.participantes = 0
    Torneo.teamSize = 0
    Torneo.roundsPerFight = 0
    Torneo.TotalCollected = 0
    Torneo.BracketSize = 0
    Erase Torneo.Bracket
    Erase Torneo.FightState
    Erase Torneo.NextBracket
    Torneo.FightsDone = 0
    ReDim Torneo.Entries(1 To 1)
    Exit Sub
ClearTournamentState_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ClearTournamentState", Erl)
End Sub

Private Sub MovePlayerToWaitSpot(ByVal EntryIndex As Integer, ByVal BracketSlot As Integer, ByVal SaveOriginalPos As Boolean)
    On Error GoTo MovePlayerToWaitSpot_Err
    Dim PlayerIndex As Integer
    Dim spotPos     As t_WorldPos
    Dim destX       As Byte
    Dim destY       As Byte
    With Torneo.Entries(EntryIndex)
        If Not IsValidUserRef(.player) Then Exit Sub
        PlayerIndex = .player.ArrayIndex
        If SaveOriginalPos Then .OriginalPos = UserList(PlayerIndex).pos
        If TournamentWaitSpotCount = 0 Then
            Call LogError("ModTorneos.MovePlayerToWaitSpot: no hay cuadros de espera cargados")
            Exit Sub
        End If
        ' Reparto circular: con más inscriptos que cuadros, comparten cuadro y caen alrededor del centro
        .WaitSpot = ((BracketSlot - 1) Mod TournamentWaitSpotCount) + 1
        spotPos = TournamentWaitSpots(.WaitSpot)
    End With
    With UserList(PlayerIndex)
        If .flags.Montado <> 0 Then
            Call DoMontar(PlayerIndex, ObjData(.invent.EquippedSaddleObjIndex), .invent.EquippedSaddleSlot, True)
        End If
        If .flags.Nadando <> 0 Or .flags.Navegando <> 0 Then
            Call DoNavega(PlayerIndex, ObjData(.invent.EquippedShipObjIndex), .invent.EquippedShipSlot)
        End If
        ' En consulta nadie puede atacarlo: se termina antes de que le toque pelear
        If .flags.EnConsulta Then
            .flags.EnConsulta = False
            Call SetModoConsulta(PlayerIndex)
            'Msg1269= Has terminado el modo consulta.
            Call WriteLocaleMsg(PlayerIndex, MSG_TERMINADO_MODO_CONSULTA_1269, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_PROMEDIO_MAYOR)
        End If
        ' Una runa o /HOGAR en curso no puede completarse en la zona de espera
        If .Counters.TimerBarra > 0 Then
            Call CancelPendingAction(PlayerIndex)
        End If
    End With
    destX = spotPos.x
    destY = spotPos.y
    Call FindLegalPos(PlayerIndex, spotPos.Map, destX, destY)
    Call WarpUserChar(PlayerIndex, spotPos.Map, destX, destY, True)
    ' WarpUserChar solo le cierra el comercio al otro usuario
    If IsValidUserRef(UserList(PlayerIndex).ComUsu.DestUsu) Then
        Call FinComerciarUsu(PlayerIndex)
    End If
    Exit Sub
MovePlayerToWaitSpot_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.MovePlayerToWaitSpot", Erl)
End Sub

Private Sub ShuffleEntryOrder(ByRef EntryOrder() As Integer, ByVal ItemCount As Integer)
    On Error GoTo ShuffleEntryOrder_Err
    Dim currentIndex As Integer
    Dim swapIndex    As Integer
    Dim swapValue    As Integer
    ' Fisher-Yates: todos los órdenes posibles tienen la misma probabilidad
    For currentIndex = ItemCount To 2 Step -1
        swapIndex = RandomNumber(1, currentIndex)
        swapValue = EntryOrder(currentIndex)
        EntryOrder(currentIndex) = EntryOrder(swapIndex)
        EntryOrder(swapIndex) = swapValue
    Next
    Exit Sub
ShuffleEntryOrder_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ShuffleEntryOrder", Erl)
End Sub

Private Function GetBracketSize(ByVal playerCount As Integer) As Integer
    On Error GoTo GetBracketSize_Err
    Dim bracketSlots As Integer
    ' Menor potencia de 2 que alcanza para todos, con la semifinal como mínimo
    bracketSlots = TOURNAMENT_MIN_PARTICIPANTS
    Do While bracketSlots < playerCount
        bracketSlots = bracketSlots * 2
    Loop
    GetBracketSize = bracketSlots
    Exit Function
GetBracketSize_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.GetBracketSize", Erl)
End Function


Private Sub StartTournamentRound()
    On Error GoTo StartTournamentRound_Err
    Dim pairCount As Integer
    pairCount = Torneo.BracketSize \ 2
    ReDim Torneo.FightState(1 To pairCount)
    ReDim Torneo.NextBracket(1 To pairCount)
    Torneo.FightsDone = 0
    If Torneo.BracketSize = TOURNAMENT_FINAL_SLOTS Then
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_FINAL_START, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    ElseIf Torneo.BracketSize = TOURNAMENT_MIN_PARTICIPANTS Then
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_SEMIFINAL_START, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    Else
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_ROUND_START, CStr(Torneo.BracketSize), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    End If
    Call ScheduleTournamentFights
    Exit Sub
StartTournamentRound_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.StartTournamentRound", Erl)
End Sub

Private Sub ScheduleTournamentFights()
    On Error GoTo ScheduleTournamentFights_Err
    Dim pairCount      As Integer
    Dim PairIndex      As Integer
    Dim arenaRoom      As Integer
    Dim allowSecondary As Boolean
    If Not Torneo.IsStarted Then Exit Sub
    pairCount = Torneo.BracketSize \ 2
    ' Antes de semifinal se usan las dos arenas; semifinal y final, solo la principal y de a uno
    allowSecondary = (Torneo.BracketSize > TOURNAMENT_MIN_PARTICIPANTS)
    For PairIndex = 1 To pairCount
        If Torneo.FightState(PairIndex) = e_TournamentFightState.TournamentFightPending Then
            If Not ResolvePairWithoutFight(PairIndex) Then
                arenaRoom = FindFreeTournamentArena(allowSecondary)
                ' Sin arena libre: este cruce y los siguientes esperan a que termine un combate
                If arenaRoom = 0 Then Exit For
                Call StartTournamentFight(PairIndex, arenaRoom)
            End If
        End If
    Next
    If Torneo.FightsDone >= pairCount Then
        Call AdvanceTournamentRound
    End If
    Exit Sub
ScheduleTournamentFights_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ScheduleTournamentFights", Erl)
End Sub

Private Function ResolvePairWithoutFight(ByVal PairIndex As Integer) As Boolean
    On Error GoTo ResolvePairWithoutFight_Err
    Dim firstEntry    As Integer
    Dim secondEntry   As Integer
    Dim firstPresent  As Boolean
    Dim secondPresent As Boolean
    firstEntry = Torneo.Bracket(PairIndex * 2 - 1)
    secondEntry = Torneo.Bracket(PairIndex * 2)
    firstPresent = IsEntryPresent(firstEntry)
    secondPresent = IsEntryPresent(secondEntry)
    ' Los dos presentes: se pelea
    If firstPresent And secondPresent Then Exit Function
    If firstPresent Then
        Torneo.NextBracket(PairIndex) = firstEntry
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_WALKOVER, Torneo.Entries(firstEntry).PlayerName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        Call MovePlayerToWaitSpot(firstEntry, PairIndex, False)
    ElseIf secondPresent Then
        Torneo.NextBracket(PairIndex) = secondEntry
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_WALKOVER, Torneo.Entries(secondEntry).PlayerName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        Call MovePlayerToWaitSpot(secondEntry, PairIndex, False)
    Else
        ' Ninguno: el lugar queda vacío y su rival de la fase siguiente pasa sin pelear
        Torneo.NextBracket(PairIndex) = 0
    End If
    Torneo.FightState(PairIndex) = e_TournamentFightState.TournamentFightDone
    Torneo.FightsDone = Torneo.FightsDone + 1
    ResolvePairWithoutFight = True
    Exit Function
ResolvePairWithoutFight_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ResolvePairWithoutFight", Erl)
End Function

Private Sub StartTournamentFight(ByVal PairIndex As Integer, ByVal Sala As Integer)
    On Error GoTo StartTournamentFight_Err
    Dim fightPlayers() As t_UserReference
    Dim firstEntry     As Integer
    Dim secondEntry    As Integer
    firstEntry = Torneo.Bracket(PairIndex * 2 - 1)
    secondEntry = Torneo.Bracket(PairIndex * 2)
    ' El primero juega del lado izquierdo (grupo A) y el segundo del derecho (grupo B)
    ReDim fightPlayers(0 To 1)
    fightPlayers(0) = Torneo.Entries(firstEntry).player
    fightPlayers(1) = Torneo.Entries(secondEntry).player
    Torneo.FightState(PairIndex) = e_TournamentFightState.TournamentFightInProgress
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_FIGHT_START, Torneo.Entries(firstEntry).PlayerName & Chr$(172) & Torneo.Entries(secondEntry).PlayerName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    Call StartTournamentChallenge(Sala, fightPlayers, Torneo.roundsPerFight, PairIndex)
    Exit Sub
StartTournamentFight_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.StartTournamentFight", Erl)
End Sub

Public Sub OnTournamentFightFinished(ByVal FightIndex As Integer, ByVal WinnerTeam As e_EquipoReto, ByVal IsDraw As Boolean)
    On Error GoTo OnTournamentFightFinished_Err
    Dim firstEntry  As Integer
    Dim secondEntry As Integer
    Dim winnerEntry As Integer
    Dim loserEntry  As Integer
    ' Un aviso viejo (torneo cancelado o ya resuelto) no hace nada
    If Not Torneo.HayTorneoaActivo Or Not Torneo.IsStarted Then Exit Sub
    If FightIndex < 1 Or FightIndex > Torneo.BracketSize \ 2 Then Exit Sub
    If Torneo.FightState(FightIndex) <> e_TournamentFightState.TournamentFightInProgress Then Exit Sub
    firstEntry = Torneo.Bracket(FightIndex * 2 - 1)
    secondEntry = Torneo.Bracket(FightIndex * 2)
    If IsDraw Then
        ' Nada los separó al agotarse el tiempo: los dos quedan descalificados por no pelear
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_DOUBLE_DISQUALIFIED, Torneo.Entries(firstEntry).PlayerName & Chr$(172) & Torneo.Entries(secondEntry).PlayerName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        Call ReleaseEntryFromTournament(firstEntry)
        Call ReleaseEntryFromTournament(secondEntry)
        Torneo.NextBracket(FightIndex) = 0
    Else
        If WinnerTeam = e_EquipoReto.Izquierda Then
            winnerEntry = firstEntry
            loserEntry = secondEntry
        Else
            winnerEntry = secondEntry
            loserEntry = firstEntry
        End If
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_FIGHT_RESULT, Torneo.Entries(winnerEntry).PlayerName & Chr$(172) & Torneo.Entries(loserEntry).PlayerName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        Call ReleaseEntryFromTournament(loserEntry)
        Torneo.NextBracket(FightIndex) = winnerEntry
        ' Su lugar en la fase siguiente: los que siguen se juntan en los primeros cuadros
        Call MovePlayerToWaitSpot(winnerEntry, FightIndex, False)
    End If
    Torneo.FightState(FightIndex) = e_TournamentFightState.TournamentFightDone
    Torneo.FightsDone = Torneo.FightsDone + 1
    ' La arena ya está libre: entra el siguiente cruce, o se arma la fase siguiente
    Call ScheduleTournamentFights
    Exit Sub
OnTournamentFightFinished_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.OnTournamentFightFinished", Erl)
End Sub

Private Sub AdvanceTournamentRound()
    On Error GoTo AdvanceTournamentRound_Err
    Dim slotIndex As Integer
    If Torneo.BracketSize <= TOURNAMENT_FINAL_SLOTS Then
        Call FinishTournament(Torneo.NextBracket(1))
        Exit Sub
    End If
    ' Los ganadores de esta fase forman el cuadro de la siguiente, en el mismo orden
    Torneo.BracketSize = Torneo.BracketSize \ 2
    ReDim Torneo.Bracket(1 To Torneo.BracketSize)
    For slotIndex = 1 To Torneo.BracketSize
        Torneo.Bracket(slotIndex) = Torneo.NextBracket(slotIndex)
    Next
    Call StartTournamentRound
    Exit Sub
AdvanceTournamentRound_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.AdvanceTournamentRound", Erl)
End Sub

Private Sub FinishTournament(ByVal ChampionEntry As Integer)
    On Error GoTo FinishTournament_Err
    Dim burnedGold    As Long
    Dim prizeGold     As Long
    Dim championIndex As Integer
    burnedGold = Int(Torneo.TotalCollected * TournamentPrizeTax)
    prizeGold = Torneo.TotalCollected - burnedGold
    If IsEntryPresent(ChampionEntry) Then
        championIndex = Torneo.Entries(ChampionEntry).player.ArrayIndex
        If prizeGold > 0 Then
            UserList(championIndex).Stats.GLD = UserList(championIndex).Stats.GLD + prizeGold
            Call WriteUpdateGold(championIndex)
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_CHAMPION, Torneo.Entries(ChampionEntry).PlayerName & Chr$(172) & PonerPuntos(prizeGold), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        Else
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_CHAMPION_NO_PRIZE, Torneo.Entries(ChampionEntry).PlayerName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        End If
        Call ReleaseEntryFromTournament(ChampionEntry)
    Else
        ' Sin campeón: el premio se quema entero
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_TOURNAMENT_NO_CHAMPION, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    End If
    Call ClearTournamentState
    Exit Sub
FinishTournament_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.FinishTournament", Erl)
End Sub

Private Sub ReleaseEntryFromTournament(ByVal EntryIndex As Integer)
    On Error GoTo ReleaseEntryFromTournament_Err
    Dim PlayerIndex As Integer
    Dim destX       As Byte
    Dim destY       As Byte
    If EntryIndex <= 0 Then Exit Sub
    With Torneo.Entries(EntryIndex)
        .Eliminated = True
        If Not IsValidUserRef(.player) Then Exit Sub
        PlayerIndex = .player.ArrayIndex
        UserList(PlayerIndex).flags.EnTorneo = False
        Call RestorePlayerVitals(PlayerIndex)
        ' Vuelve a donde estaba antes del torneo
        If .OriginalPos.Map > 0 Then
            destX = .OriginalPos.x
            destY = .OriginalPos.y
            Call FindLegalPos(PlayerIndex, .OriginalPos.Map, destX, destY)
            Call WarpUserChar(PlayerIndex, .OriginalPos.Map, destX, destY, True)
        End If
    End With
    Exit Sub
ReleaseEntryFromTournament_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ReleaseEntryFromTournament", Erl)
End Sub

' Deja al jugador con vida, maná y energía llenos
Public Sub RestorePlayerVitals(ByVal PlayerIndex As Integer)
    On Error GoTo RestorePlayerVitals_Err
    With UserList(PlayerIndex)
        If .flags.Muerto <> 0 Then Exit Sub
        .Stats.MinHp = .Stats.MaxHp
        .Stats.MinMAN = .Stats.MaxMAN
        .Stats.MinSta = .Stats.MaxSta
    End With
    Call WriteUpdateHP(PlayerIndex)
    Call WriteUpdateMana(PlayerIndex)
    Call WriteUpdateSta(PlayerIndex)
    Exit Sub
RestorePlayerVitals_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.RestorePlayerVitals", Erl)
End Sub

Private Function IsEntryPresent(ByVal EntryIndex As Integer) As Boolean
    On Error GoTo IsEntryPresent_Err
    If EntryIndex <= 0 Then Exit Function
    With Torneo.Entries(EntryIndex)
        If .Eliminated Then Exit Function
        IsEntryPresent = IsValidUserRef(.player)
    End With
    Exit Function
IsEntryPresent_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.IsEntryPresent", Erl)
End Function

Public Function IsWaitingInTournament(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsWaitingInTournament_Err
    ' Inscripto en un torneo ya comenzado (si está peleando, ya lo frena el chequeo de reto)
    IsWaitingInTournament = UserList(UserIndex).flags.EnTorneo And Torneo.IsStarted
    Exit Function
IsWaitingInTournament_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.IsWaitingInTournament", Erl)
End Function


Public Function IsValidTournamentRounds(ByVal roundsPerFight As Byte) As Boolean
    On Error GoTo IsValidTournamentRounds_Err
    ' Al mejor de 1, 3 o 5: impar y hasta el máximo
    IsValidTournamentRounds = (roundsPerFight Mod 2 = 1) And (roundsPerFight <= TOURNAMENT_MAX_ROUNDS)
    Exit Function
IsValidTournamentRounds_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.IsValidTournamentRounds", Erl)
End Function

Public Sub LoadTournamentConfig()
    On Error GoTo LoadTournamentConfig_Err
    Dim File        As clsIniManager
    Dim taxText     As String
    Dim spotCount   As Integer
    Dim spotIndex   As Integer
    Dim loadedCount As Integer
    Dim spotPos     As t_WorldPos
    ' En el arranque, LoadMainConfigFile llega antes de LoadMapData: sin mapas no se pueden validar los cuadros.
    ' La carga real se hace después, desde CargarInfoRetos en General.bas.
    If NumMaps = 0 Then Exit Sub
    Set File = New clsIniManager
    Call File.Initialize(DatPath & TOURNAMENT_DAT_FILE)
    ' Impuesto del premio: si falta o es inválido, se usa el 10%
    taxText = File.GetValue("Premio", "Impuesto")
    If LenB(taxText) = 0 Then
        TournamentPrizeTax = TOURNAMENT_PRIZE_TAX_DEFAULT
    Else
        TournamentPrizeTax = val(taxText)
        If TournamentPrizeTax < 0 Or TournamentPrizeTax >= 1 Then
            Call LogError("ModTorneos.LoadTournamentConfig: Impuesto inválido (" & taxText & "), se usa el valor por defecto")
            TournamentPrizeTax = TOURNAMENT_PRIZE_TAX_DEFAULT
        End If
    End If
    ' Cuadros de espera: solo se guardan los que tienen una posición válida
    TournamentWaitSpotCount = 0
    spotCount = val(File.GetValue("TorneoEspera", "Cantidad"))
    If spotCount > 0 Then
        ReDim TournamentWaitSpots(1 To spotCount)
        For spotIndex = 1 To spotCount
            If ParseTournamentPosition(File.GetValue("TorneoEspera", "Cuadro" & spotIndex), spotPos) Then
                loadedCount = loadedCount + 1
                TournamentWaitSpots(loadedCount) = spotPos
            Else
                Call LogError("ModTorneos.LoadTournamentConfig: Cuadro" & spotIndex & " inválido")
            End If
        Next
        TournamentWaitSpotCount = loadedCount
    End If
    If TournamentWaitSpotCount = 0 Then
        Call LogError("ModTorneos.LoadTournamentConfig: no hay cuadros de espera válidos en " & TOURNAMENT_DAT_FILE)
    End If
    Set File = Nothing
    Exit Sub
LoadTournamentConfig_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.LoadTournamentConfig", Erl)
End Sub

Private Function ParseTournamentPosition(ByVal RawValue As String, ByRef result As t_WorldPos) As Boolean
    On Error GoTo ParseTournamentPosition_Err
    Dim positionFields() As String
    ' Formato: MAPA-X-Y
    positionFields = Split(Trim$(RawValue), POSITION_FIELD_SEPARATOR)
    If UBound(positionFields) <> POSITION_FIELD_COUNT - 1 Then Exit Function
    result.Map = val(positionFields(0))
    result.x = val(positionFields(1))
    result.y = val(positionFields(2))
    ParseTournamentPosition = InMapBounds(result.Map, result.x, result.y)
    Exit Function
ParseTournamentPosition_Err:
    Call TraceError(Err.Number, Err.Description, "ModTorneos.ParseTournamentPosition", Erl)
End Function
