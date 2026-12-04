VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ScenarioDeathMatch"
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
Const configPath = "../dat/Scenarios/DeathMatch.ini"
Implements IBaseScenario

Private Type t_SpawnItems
    ItemId As Integer
    ItemCount As Integer
    StackCount As Single
    InitialStacks As Single
    timer As t_Timer
End Type

Private Const ARENA_CENTER        As Integer = 50
Private Const ARENA_MAX_HALF_SIZE As Integer = 45
Private Const SCORE_KILL          As Integer = 3
Private Const SCORE_ASSIST        As Integer = 1
Private Const SCORE_DEATH         As Integer = -1

'Pociones sacadas al entrar. Clave "UserId:Slot" -> Array(ObjIndex, Amount). Clave "UserId" marca que ya se guardaron
Dim StoredPotions              As New Dictionary
Dim m_MatchFinished            As Boolean
Dim MapNumber                  As Integer
Dim TargetScore                As Integer
Dim MaxTime                    As Long
Dim PlayerRespawnTime          As Long
Dim CountdownTimer             As t_Timer
Dim BroadCastTimer             As t_Timer
Dim ScoreBroadcastTimer        As t_Timer
Dim UpdateIndex                As Integer
Dim Board                      As New ScoreBoard
Dim LastFrameTime              As Long
Dim ElapsedTime                As Long
Dim PlayerRespawn              As New Dictionary
Dim ItemsToSpawn()             As t_SpawnItems
Dim MapDropItems               As Boolean
Dim PrevMapState               As Integer
Dim SafeFigthState             As Boolean
Dim FriendlyFireState          As Boolean
Dim FightAreaTopLeft           As t_Position
Dim FightAreaBottomRight       As t_Position
Dim PlayerAreaIncreaseModifier As Single
Dim RingLimiterHItemID         As Long
Dim RingLimiterVItemID         As Long
Dim RingLimiterTRItemID        As Long
Dim RingLimiterTLItemID        As Long
Dim RingLimiterBRItemID        As Long
Dim RingLimiterBLItemID        As Long
Dim MinArenaSize               As Integer
Dim LobbyIndex                 As Integer
Dim m_Closed                   As Boolean

Private Sub Class_Initialize()
    On Error GoTo DeathMatch_Initialize_Err:
    m_Closed = False
    Debug.Assert FileExist(DatPath & configPath)
    Dim ScenarioIni As clsIniManager
    Dim OriginalMap As Integer
    Set ScenarioIni = New clsIniManager
    Call ScenarioIni.Initialize(DatPath & configPath)
    OriginalMap = val(ScenarioIni.GetValue("INIT", "MapNumber"))
    MapNumber = InstanceManager.GetNextAvailableInstance
    Call InstanceManager.CloneMap(OriginalMap, MapNumber)
    MaxTime = val(ScenarioIni.GetValue("INIT", "MaxTime"))
    PlayerRespawnTime = val(ScenarioIni.GetValue("INIT", "PlayerRespawnTime"))
    MaxTime = MaxTime * 1000
    PlayerRespawnTime = PlayerRespawnTime * 1000
    PlayerAreaIncreaseModifier = val(ScenarioIni.GetValue("INIT", "PlayerAreaIncreaseModifier")) / 10
    RingLimiterHItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterHItemId"))
    RingLimiterVItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterVItemID"))
    RingLimiterTRItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterTRItemID"))
    RingLimiterTLItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterTLItemID"))
    RingLimiterBRItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterBRItemID"))
    RingLimiterBLItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterBLItemID"))
    MinArenaSize = val(ScenarioIni.GetValue("INIT", "MinArenaSize"))
    TargetScore = val(ScenarioIni.GetValue("INIT", "TargetScore"))
    UpdateIndex = AddUpdateScenario(Me)
    Call CustomScenarios.SetCustomScenario(MapNumber, Me)
    Call LoadItemsToSpawn(ScenarioIni)
    Exit Sub
DeathMatch_Initialize_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.Initialize ", Erl)
End Sub

Private Sub LoadItemsToSpawn(ScenearioIni As clsIniManager)
    Dim ItemCount    As Integer
    Dim i            As Integer
    Dim spawInterval As Long
    ItemCount = val(ScenearioIni.GetValue("INIT", "SpawnItems"))
    ReDim ItemsToSpawn(ItemCount) As t_SpawnItems
    For i = 0 To ItemCount - 1
        ItemsToSpawn(i).ItemId = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "ItemId"))
        ItemsToSpawn(i).ItemCount = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "ItemCount"))
        ItemsToSpawn(i).StackCount = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "StackCount")) / 10
        ItemsToSpawn(i).InitialStacks = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "InitialStacks")) / 10
        spawInterval = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "SpawnInterval"))
        Call SetTimer(ItemsToSpawn(i).timer, spawInterval * 1000)
    Next i
End Sub

Private Function IsEventPotion(ByVal ObjIndex As Integer) As Boolean
    On Error GoTo IsEventPotion_Err
    If ObjIndex <= 0 Then
        Exit Function
    End If
    If ObjData(ObjIndex).OBJType <> e_OBJType.otPotions Then
        Exit Function
    End If
    Select Case ObjData(ObjIndex).TipoPocion
        Case e_PotionType.ModifiesHp, e_PotionType.ModifiesMp, e_PotionType.ModifiesAgility, e_PotionType.ModifiesStrength
            IsEventPotion = True
    End Select
    Exit Function
IsEventPotion_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.IsEventPotion", Erl)
End Function

Private Function FindEmptyInventorySlot(ByVal UserIndex As Integer) As Integer
    On Error GoTo FindEmptyInventorySlot_Err
    Dim Slot As Integer
    For Slot = 1 To UBound(UserList(UserIndex).invent.Object)
        If UserList(UserIndex).invent.Object(Slot).ObjIndex = 0 Then
            FindEmptyInventorySlot = Slot
            Exit Function
        End If
    Next Slot
    Exit Function
FindEmptyInventorySlot_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.FindEmptyInventorySlot", Erl)
End Function

Private Sub StorePlayerPotions(ByVal UserIndex As Integer)
    On Error GoTo StorePlayerPotions_Err
    Dim Slot As Integer
    With UserList(UserIndex)
        'Si ya se guardaron (reingreso o reconexion) no se vuelve a hacer
        If StoredPotions.Exists(CStr(.Id)) Then
            Exit Sub
        End If
        For Slot = 1 To UBound(.invent.Object)
            If IsEventPotion(.invent.Object(Slot).ObjIndex) Then
                Call StoredPotions.Add(CStr(.Id) & ":" & Slot, Array(.invent.Object(Slot).ObjIndex, .invent.Object(Slot).Amount))
                Call QuitarUserInvItem(UserIndex, Slot, .invent.Object(Slot).Amount)
            End If
        Next Slot
        Call StoredPotions.Add(CStr(.Id), True)
        Call UpdateUserInv(True, UserIndex, 0)
    End With
    Exit Sub
StorePlayerPotions_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.StorePlayerPotions", Erl)
End Sub

Private Sub RestorePlayerPotions(ByVal UserIndex As Integer)
    On Error GoTo RestorePlayerPotions_Err
    Dim Slot       As Integer
    Dim TargetSlot As Integer
    Dim StoredKey  As String
    Dim StoredItem As Variant
    With UserList(UserIndex)
        If Not StoredPotions.Exists(CStr(.Id)) Then
            Exit Sub
        End If
        'Primero se borran las pociones juntadas durante el evento
        For Slot = 1 To UBound(.invent.Object)
            If IsEventPotion(.invent.Object(Slot).ObjIndex) Then
                Call QuitarUserInvItem(UserIndex, Slot, .invent.Object(Slot).Amount)
            End If
        Next Slot
        'Despues se devuelven las originales, a su mismo slot si esta libre
        For Slot = 1 To UBound(.invent.Object)
            StoredKey = CStr(.Id) & ":" & Slot
            If StoredPotions.Exists(StoredKey) Then
                StoredItem = StoredPotions.item(StoredKey)
                TargetSlot = Slot
                If .invent.Object(TargetSlot).ObjIndex <> 0 Then
                    TargetSlot = FindEmptyInventorySlot(UserIndex)
                End If
                If TargetSlot > 0 Then
                    .invent.Object(TargetSlot).ObjIndex = StoredItem(0)
                    .invent.Object(TargetSlot).Amount = StoredItem(1)
                    .invent.Object(TargetSlot).elementalTags = 0
                    .invent.NroItems = .invent.NroItems + 1
                Else
                    Call LogInfoServidor("DeathMatch: sin lugar para devolver a " & .Name & " el obj " & StoredItem(0) & " x" & StoredItem(1))
                End If
                Call StoredPotions.Remove(StoredKey)
            End If
        Next Slot
        Call StoredPotions.Remove(CStr(.Id))
        Call UpdateUserInv(True, UserIndex, 0)
    End With
    Exit Sub
RestorePlayerPotions_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.RestorePlayerPotions", Erl)
End Sub

Private Sub UpdateFightAreaForPlayerCount()
    On Error GoTo UpdateFightAreaForPlayerCount_Err
    Dim Size As Integer
    Size = MinArenaSize + LobbyList(LobbyIndex).RegisteredPlayers * PlayerAreaIncreaseModifier
    If Size > ARENA_MAX_HALF_SIZE Then
        Size = ARENA_MAX_HALF_SIZE
    End If
    FightAreaTopLeft.x = ARENA_CENTER - Size
    FightAreaTopLeft.y = ARENA_CENTER - Size
    FightAreaBottomRight.x = ARENA_CENTER + Size
    FightAreaBottomRight.y = ARENA_CENTER + Size
    Exit Sub
UpdateFightAreaForPlayerCount_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.UpdateFightAreaForPlayerCount", Erl)
End Sub

Private Sub LimitFightArea()
    Dim x     As Integer
    Dim y     As Integer
    Dim MiObj As t_Obj
    MiObj.amount = 1
    MiObj.ObjIndex = RingLimiterHItemID
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    Call UpdateFightAreaForPlayerCount
    For x = FightAreaTopLeft.x To FightAreaBottomRight.x
        SpawnPos.x = x
        SpawnPos.y = FightAreaTopLeft.y - 1
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        SpawnPos.y = FightAreaBottomRight.y + 1
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        Call BlockAndInform(MapNumber, x, FightAreaTopLeft.y - 1, 1)
        Call BlockAndInform(MapNumber, x, FightAreaBottomRight.y + 1, 1)
    Next x
    MiObj.ObjIndex = RingLimiterVItemID
    For y = FightAreaTopLeft.y To FightAreaBottomRight.y
        SpawnPos.x = FightAreaTopLeft.x - 1
        SpawnPos.y = y
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        SpawnPos.x = FightAreaBottomRight.x + 1
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        Call BlockAndInform(MapNumber, FightAreaTopLeft.x - 1, y, 1)
        Call BlockAndInform(MapNumber, FightAreaBottomRight.x + 1, y, 1)
    Next y
    MiObj.ObjIndex = RingLimiterTLItemID
    SpawnPos.x = FightAreaTopLeft.x - 1
    SpawnPos.y = FightAreaTopLeft.y - 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
    MiObj.ObjIndex = RingLimiterTRItemID
    SpawnPos.x = FightAreaBottomRight.x + 1
    SpawnPos.y = FightAreaTopLeft.y - 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
    MiObj.ObjIndex = RingLimiterBLItemID
    SpawnPos.x = FightAreaTopLeft.x - 1
    SpawnPos.y = FightAreaBottomRight.y + 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
    MiObj.ObjIndex = RingLimiterBRItemID
    SpawnPos.x = FightAreaBottomRight.x + 1
    SpawnPos.y = FightAreaBottomRight.y + 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
End Sub

Private Sub CloseScenario()
    On Error GoTo CloseScenario_Err:
    If m_Closed Then
        Call LogInfoServidor("Calling CloseScenario() but the Scenario was already closed")
        Exit Sub
    End If
    m_Closed = True
    Call ModLobby.ReturnAllPlayers(LobbyList(LobbyIndex))
    Set LobbyList(LobbyIndex).Scenario = Nothing
    Call ModLobby.UpdateLobbyState(LobbyList(LobbyIndex), e_LobbyState.UnInitilized)
    Call ClearMap
    If MapNumber > 0 Then
        Call ReleaseInstance(MapNumber)
        MapNumber = 0
        Call ReleaseLobby(LobbyIndex)
    End If
    Exit Sub
CloseScenario_Err:
    Call TraceError(Err.Number, Err.Description, "ScenarioHunt.CloseScenario ", Erl)
End Sub

Private Sub ClearMap()
    On Error GoTo ClearMap_Err:
    CustomScenarios.RemoveCustomScenario (MapNumber)
    CustomScenarios.RemoveUpdateScenario (UpdateIndex)
    MapInfo(MapNumber).DropItems = MapDropItems
    MapInfo(MapNumber).Seguro = PrevMapState
    MapInfo(MapNumber).SafeFightMap = SafeFigthState
    MapInfo(MapNumber).FriendlyFire = FriendlyFireState
    Dim i As Integer
    If FightAreaTopLeft.x < FightAreaBottomRight.x Then
        For i = FightAreaTopLeft.x - 1 To FightAreaBottomRight.x + 1
            Call BlockAndInform(MapNumber, i, FightAreaTopLeft.y - 1, 0)
            Call BlockAndInform(MapNumber, i, FightAreaBottomRight.y + 1, 0)
        Next i
        For i = FightAreaTopLeft.y To FightAreaBottomRight.y
            Call BlockAndInform(MapNumber, FightAreaTopLeft.x - 1, i, 0)
            Call BlockAndInform(MapNumber, FightAreaBottomRight.x + 1, i, 0)
        Next i
    End If
    Exit Sub
ClearMap_Err:
    Call TraceError(Err.Number, Err.Description, "ScenarioHunt.ClearMap", Erl)
End Sub

Public Sub IBaseScenario_SetLobbyIndex(ByVal value As Integer)
    LobbyIndex = value
    Call ConfigMapLobby
End Sub

Public Function IBaseScenario_GetScenarioName() As String
    IBaseScenario_GetScenarioName = "DeathMatch"
End Function

Public Sub IBaseScenario_BroadcastOpenScenario()
    'queda pendiente hacer un mensaje de broadcast de deathmatch
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgDeathMatchInstructions, "", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
End Sub

Public Sub IBaseScenario_SendRules(ByVal UserIndex As Integer)
    Call SendData(SendTarget.ToIndex, UserIndex, PrepareMessageLocaleMsg(MsgDeathMathInstructions, "", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
End Sub

Public Function IBaseScenario_GetExtraInterfaces() As Long
    IBaseScenario_GetExtraInterfaces = 0
End Function

Public Sub IBaseScenario_Reset()
End Sub

Public Function IBaseScenario_RequiresSpawn() As Boolean
    IBaseScenario_RequiresSpawn = False
End Function

Public Function IBaseScenario_ValidateUser(ByVal UserIndex As Integer) As Integer
End Function

Public Sub IBaseScenario_WillSummonPlayer(ByVal UserIndex As Integer)
    On Error GoTo WillSummonPlayer_Err
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    SpawnPos.x = RandomNumber(ARENA_CENTER - MinArenaSize, ARENA_CENTER + MinArenaSize)
    SpawnPos.y = RandomNumber(ARENA_CENTER - MinArenaSize, ARENA_CENTER + MinArenaSize)
    LobbyList(LobbyIndex).SummonCoordinates = SpawnPos
    Call Board.AddPlayer(UserIndex)
    Call modScenarioPotions.StorePlayerPotions(StoredPotions, UserIndex)
    Exit Sub
WillSummonPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.WillSummonPlayer", Erl)
End Sub

Public Sub IBaseScenario_UpdateLobbyState(ByVal oldState As e_LobbyState, ByRef NewState As e_LobbyState)
    If oldState = NewState Then
        Exit Sub
    End If
    If NewState = InProgress Then
        Call SetTimer(CountdownTimer, 1000)
    End If
    If NewState = Closed Then
        Call MatchCompleted
    End If
End Sub

Public Sub IBaseScenario_PlayerKillNpc(ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByVal SourceType As e_DamageSourceType, ByVal SourceIndex As Integer)
End Sub

Public Sub IBaseScenario_NPcKillPlayer(ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByVal SourceType As e_DamageSourceType, ByVal SourceIndex As Integer)
End Sub

Public Sub IBaseScenario_PlayerKillPlayer(ByVal killerIndex As Integer, ByVal deadIndex As Integer, ByVal SourceType As e_DamageSourceType, ByVal SourceIndex As Integer)
    On Error GoTo PlayerKillPlayer_Err
    Dim AssistIndex As Integer
    Call Board.UpdatePlayerScore(deadIndex, SCORE_DEATH)
    If killerIndex = deadIndex Then
        Exit Sub
    End If
    If Board.UpdatePlayerScore(killerIndex, SCORE_KILL) >= TargetScore Then
        Call SendData(SendTarget.ToMap, MapNumber, PrepareMessageLocaleMsg(MSG_TENEMOS_GANADOR_1889, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1889=¡Tenemos un ganador!
        Call MatchCompleted
        Exit Sub
    End If
    If TicksElapsed(UserList(deadIndex).flags.LastAttackedByUserTime, GlobalFrameTime) >= AssistDamageValidTime Then
        Exit Sub
    End If
    If Not IsValidUserRef(UserList(deadIndex).flags.LastAttacker) Then
        Exit Sub
    End If
    AssistIndex = UserList(deadIndex).flags.LastAttacker.ArrayIndex
    If AssistIndex = killerIndex Then
        Exit Sub
    End If
    If Board.UpdatePlayerScore(AssistIndex, SCORE_ASSIST) >= TargetScore Then
        Call SendData(SendTarget.ToMap, MapNumber, PrepareMessageLocaleMsg(MSG_TENEMOS_GANADOR_1889, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1889=¡Tenemos un ganador!
        Call MatchCompleted
    End If
    Exit Sub
PlayerKillPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.PlayerKillPlayer", Erl)
End Sub

Public Sub IBaseScenario_Update()
    Dim nowRaw    As Long
    Dim frametime As Long
    nowRaw = GetTickCountRaw()
    frametime = CLng(TicksElapsed(LastFrameTime, nowRaw))
    LastFrameTime = nowRaw
    If LobbyList(LobbyIndex).State = e_LobbyState.InProgress Then
        If CountdownTimer.Occurrences < 10 Then
            If UpdateTime(CountdownTimer, frametime) Then
                If CountdownTimer.Occurrences >= 10 Then
                    Call StartGame
                Else
                    Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_MATANZA_INICIARA_MINUTOS, (10 - CountdownTimer.Occurrences), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1890=La matanza iniciará en ¬1 minutos.
                End If
            End If
            Exit Sub
        End If
        Call RespawnPlayers
        Call RespawnItems(frametime)
        ElapsedTime = ElapsedTime + frametime
        If ElapsedTime > MaxTime Then
            Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_ACABO_TIEMPO, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1881=¡Se acabó el tiempo!
            Call MatchCompleted
        Else
            If UpdateTime(BroadCastTimer, frametime) Then
                Call BroadcastPendingTime(frametime)
            End If
            If UpdateTime(ScoreBroadcastTimer, frametime) Then
                Call Board.PublishScoreboard(SendTarget.toMap, MapNumber, LobbyList(LobbyIndex), False)
            End If
        End If
    ElseIf LobbyList(LobbyIndex).State = e_LobbyState.Completed Then
        If CountdownTimer.Occurrences < 10 Then
            If UpdateTime(CountdownTimer, frametime) Then
                If CountdownTimer.Occurrences >= 10 Then
                    Call CloseScenario
                Else
                    Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_MAPA_CERRARA, 10 - CountdownTimer.Occurrences, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1882=El mapa se cerrará en ¬1
                End If
            End If
            Exit Sub
        End If
    ElseIf LobbyList(LobbyIndex).State = e_LobbyState.AcceptingPlayers Then
        Call UpdateWaitingForPlayers(frametime, LobbyList(LobbyIndex))
    ElseIf LobbyList(LobbyIndex).State = e_LobbyState.Closed Then
        Call CloseScenario
    End If
End Sub

Public Sub IBaseScenario_OnUserDisconnected(ByVal UserIndex As Integer)
    On Error GoTo OnUserDisconnected_Err
    Call Board.DisconnectUser(UserIndex, UserList(UserIndex).Id)
    Call modScenarioPotions.RestorePlayerPotions(StoredPotions, UserIndex)
    'Su indice puede quedar para otro jugador: no debe reaparecer
    If PlayerRespawn.Exists(UserIndex) Then
        Call PlayerRespawn.Remove(UserIndex)
    End If
    Exit Sub
OnUserDisconnected_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.OnUserDisconnected", Erl)
End Sub

Public Sub IBaseScenario_OnUserReconnect(ByVal UserIndex As Integer)
    Call Board.RestoreDisconnectUser(UserIndex, UserList(UserIndex).Id)
End Sub

Private Sub StartGame()
    Call SetTimer(BroadCastTimer, 60000)
    Call SetTimer(ScoreBroadcastTimer, 20000)
    LastFrameTime = GetTickCountRaw()
    Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_INICIE_MASACRE, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1893=¡Que inicie la masacre!
    ElapsedTime = 0
    Call LimitFightArea
    Dim i As Integer
    For i = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
        Dim SpawnPos As t_WorldPos
        SpawnPos.Map = MapNumber
        SpawnPos.x = RandomNumber(FightAreaTopLeft.x, FightAreaBottomRight.x)
        SpawnPos.y = RandomNumber(FightAreaTopLeft.y, FightAreaBottomRight.y)
        If LobbyList(LobbyIndex).Players(i).IsSummoned Then
            If IsValidUserRef(LobbyList(LobbyIndex).Players(i).User) Then
                Call WarpToLegalPos(LobbyList(LobbyIndex).Players(i).User.ArrayIndex, MapNumber, SpawnPos.x, SpawnPos.y, True, True)
            End If
        End If
    Next i
    Dim j             As Integer
    Dim InitialStacks As Integer
    For i = 0 To UBound(ItemsToSpawn) - 1
        InitialStacks = ItemsToSpawn(i).InitialStacks * LobbyList(LobbyIndex).RegisteredPlayers
        For j = 1 To InitialStacks
            Call SpawnItem(ItemsToSpawn(i).ItemId, ItemsToSpawn(i).ItemCount)
        Next j
    Next i
    Call ConfigMapEvent
End Sub

Private Sub Respawn(ByVal player As Integer)
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    SpawnPos.x = RandomNumber(FightAreaTopLeft.x, FightAreaBottomRight.x)
    SpawnPos.y = RandomNumber(FightAreaTopLeft.y, FightAreaBottomRight.y)
    Call WarpToLegalPos(player, MapNumber, SpawnPos.x, SpawnPos.y, True, True)
    Call RevivirUsuario(player)
    UserList(player).Counters.timeFx = 3
    Call SendData(SendTarget.ToPCAliveArea, player, PrepareMessageParticleFX(UserList(player).Char.charindex, e_ParticleEffects.Corazones, 100, False, , UserList(player).pos.x, _
            UserList(player).pos.y))
    Call SendData(SendTarget.ToPCAliveArea, player, PrepareMessagePlayWave("104", UserList(player).pos.x, UserList(player).pos.y))
End Sub

Private Sub MatchCompleted()
    On Error GoTo MatchCompleted_Err
    Dim i As Integer
    If m_MatchFinished Then
        Exit Sub
    End If
    m_MatchFinished = True
    MapInfo(MapNumber).Seguro = 1
    Call SetTimer(CountdownTimer, 1000)
    For i = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
        If IsValidUserRef(LobbyList(LobbyIndex).Players(i).User) Then
            Call modScenarioPotions.RestorePlayerPotions(StoredPotions, LobbyList(LobbyIndex).Players(i).User.ArrayIndex)
        End If
    Next i
    LobbyList(LobbyIndex).State = Completed
    ElapsedTime = MaxTime
    If Not LobbyList(LobbyIndex).Canceled Then
        Call Board.PublishScoreboard(SendTarget.toMap, MapNumber, LobbyList(LobbyIndex), True)
        Call GiveRewards
    End If
    Call CustomScenarios.ClearMap(MapNumber)
    MapInfo(MapNumber).Seguro = 1
    MapInfo(MapNumber).SafeFightMap = False
    Exit Sub
MatchCompleted_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.MatchCompleted", Erl)
End Sub

Private Sub BroadcastPendingTime(ByVal frametime As Long)
    Dim pendingTime As Long
    'we add frame time here again so we round up
    pendingTime = (MaxTime - ElapsedTime + frametime) / 1000
    If pendingTime > MaxTime / 2000 Then
        Exit Sub
    ElseIf pendingTime >= 60 Then
        pendingTime = pendingTime / 60
        Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_QUEDAN_MINUTOS_1894, CStr(pendingTime), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1894=Quedan ¬1 minutos.
    ElseIf pendingTime <= 10 Then
        Call SendData(SendTarget.toMap, MapNumber, PrepareMessageConsoleMsg(pendingTime, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    End If
    If pendingTime <= 1 Then
        Call SetTimer(BroadCastTimer, 1000)
    End If
End Sub

Private Sub RespawnPlayers()
    Dim key         As Variant
    Dim Keys        As Variant
    Dim currentTime As Long
    Dim RespawnInfo As clsRespawnInfo
    Dim i           As Integer
    currentTime = GetTickCountRaw()
    Keys = PlayerRespawn.Keys
    For Each key In Keys
        Set RespawnInfo = PlayerRespawn.Item(key)
        If TicksElapsed(RespawnInfo.RespawnTime, currentTime) > PlayerRespawnTime Then
            Call Respawn(key)
            For i = 0 To RespawnInfo.EquipedElementCount - 1
                Call EquiparInvItem(key, RespawnInfo.GetActiveSlot(i))
            Next i
            If RespawnInfo.HasPowerUp Then
                With UserList(key)
                    .Stats.UserAtributos(1) = RespawnInfo.Strength
                    .Stats.UserAtributos(2) = RespawnInfo.Agility
                    .flags.DuracionEfecto = RespawnInfo.PowerUpTime
                    Call WriteFYA(key)
                End With
            End If
            Call PlayerRespawn.Remove(key)
        End If
    Next key
End Sub

Private Sub RespawnItems(ByVal frametime As Long)
    On Error GoTo RespawnItems_Err
    Dim i             As Integer
    Dim j             As Integer
    Dim StackToCreate As Integer
    For i = 0 To UBound(ItemsToSpawn) - 1
        If UpdateTime(ItemsToSpawn(i).timer, frametime) Then
            StackToCreate = ItemsToSpawn(i).StackCount * LobbyList(LobbyIndex).RegisteredPlayers
            For j = 1 To StackToCreate
                Call SpawnItem(ItemsToSpawn(i).ItemId, ItemsToSpawn(i).ItemCount)
            Next j
        End If
    Next i
    Exit Sub
RespawnItems_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.RespawnItems", Erl)
End Sub

Private Sub SpawnItem(ByVal ItemId As Integer, ByVal StackSize As Integer)
    Dim MiObj As t_Obj
    MiObj.amount = StackSize
    MiObj.ObjIndex = ItemId
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    SpawnPos.x = RandomNumber(FightAreaTopLeft.x, FightAreaBottomRight.x)
    SpawnPos.y = RandomNumber(FightAreaTopLeft.y, FightAreaBottomRight.y)
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
End Sub

Private Sub ConfigMapEvent()
    MapInfo(MapNumber).Seguro = 0
    MapInfo(MapNumber).SinInviOcul = True
    MapInfo(MapNumber).SafeFightMap = True
    MapInfo(MapNumber).FriendlyFire = False
End Sub

Private Sub ConfigMapLobby()
    PrevMapState = MapInfo(MapNumber).Seguro
    MapDropItems = MapInfo(MapNumber).DropItems
    SafeFigthState = MapInfo(MapNumber).SafeFightMap
    FriendlyFireState = MapInfo(MapNumber).FriendlyFire
    MapInfo(MapNumber).Seguro = 1
    MapInfo(MapNumber).SinInviOcul = True
    MapInfo(MapNumber).DropItems = False
End Sub

Public Sub IBaseScenario_GetNextWaypointForNpc(ByVal NpcIndex As Integer, ByRef PosX As Integer, ByRef PosY As Integer)
End Sub

Public Sub IBaseScenario_NpcDie(ByVal NpcIndex)
End Sub

Public Sub IBaseScenario_UserDie(ByVal UserIndex)
    Dim RespawnInfo As clsRespawnInfo
    Set RespawnInfo = New clsRespawnInfo
    RespawnInfo.RespawnTime = GetTickCountRaw()
    With UserList(UserIndex)
        Dim i As Integer
        For i = LBound(.invent.Object) To UBound(.invent.Object)
            If .invent.Object(i).Equipped Then
                Call RespawnInfo.AddEquipedElement(i)
            End If
        Next i
        If .flags.TomoPocion Then
            RespawnInfo.HasPowerUp = True
            RespawnInfo.PowerUpTime = .flags.DuracionEfecto
            RespawnInfo.Strength = .Stats.UserAtributos(1)
            RespawnInfo.Agility = .Stats.UserAtributos(2)
        End If
    End With
    Call PlayerRespawn.Add(UserIndex, RespawnInfo)
End Sub

Sub GiveRewards()
    On Error GoTo GiveRewards_Err:
    Dim Teams()         As String
    Dim Rewards(1 To 3) As Long
    Dim Reward          As Long
    Dim Ranking()       As e_Rank
    Dim RewardStr       As String
    Dim i               As Integer
    Dim j               As Integer
    Dim LastRankPosition As Integer
    If (LobbyList(LobbyIndex).TeamSize = 0) Then
        LobbyList(LobbyIndex).TeamSize = 1 'cero division check
    End If
    If (LobbyList(LobbyIndex).RegisteredPlayers / LobbyList(LobbyIndex).TeamSize) = 2 Then
        Rewards(1) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.55
        Rewards(2) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.35
    Else
        Rewards(1) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.4
        Rewards(2) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.3
        Rewards(3) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.2
    End If
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgMatchComplete, Me.IBaseScenario_GetScenarioName(), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    If LobbyList(LobbyIndex).TeamSize > 1 Then
        ReDim Teams(0 To LobbyList(LobbyIndex).RegisteredPlayers / LobbyList(LobbyIndex).TeamSize) As String
        Ranking = Board.GetTeamRanking(LobbyList(LobbyIndex))
        'La posicion 0 es relleno: se premian hasta 3 equipos, o menos si no hay tantos
        LastRankPosition = UBound(Ranking)
        If LastRankPosition > 3 Then
            LastRankPosition = 3
        End If
        For i = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
            If IsValidUserRef(LobbyList(LobbyIndex).Players(i).User) Then
                Teams(LobbyList(LobbyIndex).Players(i).team) = Teams(LobbyList(LobbyIndex).Players(i).team) & UserList(LobbyList(LobbyIndex).Players(i).User.ArrayIndex).name & " "
            End If
        Next i
        For i = 1 To LastRankPosition
            If LobbyList(LobbyIndex).AvailableInscriptionMoney > 0 Then
                Reward = Rewards(i) / LobbyList(LobbyIndex).TeamSize
                For j = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
                    If IsValidUserRef(LobbyList(LobbyIndex).Players(j).User) Then
                        If LobbyList(LobbyIndex).Players(j).team = Ranking(i).PlayerIndex Then
                            Call GiveGoldToPlayer(LobbyList(LobbyIndex), j, Reward)
                        End If
                    End If
                Next j
                RewardStr = ", ganaron " & PonerPuntos(Reward) & " Modenas de oro cada uno."
            End If
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_PUNTOS, i & "¬" & Teams(Ranking(i).PlayerIndex) & "¬" & Ranking(i).Score & "¬" & RewardStr, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1744=¬1) ¬2: ¬3 puntos¬4
        Next i
    Else
        Ranking = Board.GetRanking(3)
        For i = 0 To UBound(Ranking) - 1
            If LobbyList(LobbyIndex).AvailableInscriptionMoney > 0 Then
                For j = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
                    If IsValidUserRef(LobbyList(LobbyIndex).Players(j).User) Then
                        If LobbyList(LobbyIndex).Players(j).User.ArrayIndex = Ranking(i).PlayerIndex Then
                            Call GiveGoldToPlayer(LobbyList(LobbyIndex), j, Rewards(i + 1))
                            Exit For
                        End If
                    End If
                Next j
                RewardStr = ", gano " & PonerPuntos(Rewards(i + 1)) & " Modenas de oro."
            End If
            If Ranking(i).PlayerIndex > 0 Then
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_PUNTOS_1824, (i + 1) & "¬" & UserList(Ranking(i).PlayerIndex).name & "¬" & Ranking(i).Score & "¬" & _
                        RewardStr, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) ' Msg1824=¬1) ¬2: ¬3 puntos¬4
            End If
        Next i
    End If
    Exit Sub
GiveRewards_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.GiveRewards ", Erl)
End Sub
