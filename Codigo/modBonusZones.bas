Attribute VB_Name = "modBonusZones"
Option Explicit

Private Const BONUS_ZONES_DAT_FILE   As String = "ZonasBonus.dat"
Private Const STATE_DATE_FORMAT      As String = "yyyy-mm-dd hh:nn:ss"
Private Const GM_COMMAND_LIST        As String = "ZONAS"
Private Const GM_COMMAND_ZONE        As String = "ZONA "
Private Const GM_COMMAND_OFF         As String = "OFF "
Private Const SECONDS_PER_MINUTE     As Long = 60
Private Const PERCENT_BASE           As Double = 100

Private Type t_BonusRange
    MinValue As Long
    MaxValue As Long
End Type

Private Type t_BonusTier
    MinLevel      As Integer
    MaxLevel      As Integer
    ZoneCount     As Integer
    LastZoneIndex As Integer
End Type

Private Type t_BonusZone
    ZoneName  As String
    tierIndex As Integer
    MapCount  As Integer
    NeedsUnderworld As Boolean
    maps()    As Integer
End Type

' ZoneIndex = 0: el lugar esta en espera y NextChange es la hora del proximo sorteo
Private Type t_BonusSlot
    zoneIndex         As Integer
    ExpBonus          As Long
    GoldBonus         As Long
    NextChange        As Date
    MinutesToReminder As Long
End Type

Private m_Enabled         As Boolean
Private m_DurationRange   As t_BonusRange
Private m_WaitRange       As t_BonusRange
Private m_FirstWaitRange  As t_BonusRange
Private m_ExpRange        As t_BonusRange
Private m_GoldRange       As t_BonusRange
Private m_BothChance      As Long
Private m_ExpOnlyChance   As Long
Private m_GoldOnlyChance  As Long
Private m_ReminderMinutes As Long
Private m_SlotCount       As Integer
Private m_TierCount       As Integer
Private m_ZoneCount       As Integer
Private m_MapCount        As Integer
Private m_Slots()         As t_BonusSlot
Private m_Tiers()         As t_BonusTier
Private m_Zones()         As t_BonusZone
Private m_MapSlot()       As Integer

Public Sub LoadBonusZones()
    On Error GoTo LoadBonusZones_Err
    Dim IniFile   As clsIniManager
    Dim slotIndex As Integer
    m_Enabled = False
    m_MapCount = 0
    If Not FileExist(DatPath & BONUS_ZONES_DAT_FILE, vbArchive) Then
        Call LogError("modBonusZones: falta " & BONUS_ZONES_DAT_FILE & ", el sistema queda deshabilitado")
        Exit Sub
    End If
    Set IniFile = New clsIniManager
    Call IniFile.Initialize(DatPath & BONUS_ZONES_DAT_FILE)
    If Trim$(IniFile.GetValue("INIT", "MaxZonasActivas")) = "0" Then
        Call LogInfoServidor("Zonas bonus: deshabilitadas (MaxZonasActivas=0)")
        Exit Sub
    End If
    If Not LoadBonusSettings(IniFile) Then
        Call LogError("modBonusZones: valores invalidos en [INIT] de " & BONUS_ZONES_DAT_FILE & ", el sistema queda deshabilitado")
        Exit Sub
    End If
    Call LoadBonusTiers(IniFile)
    If Not LoadBonusZoneList(IniFile) Then
        Call LogError("modBonusZones: no hay zonas validas en " & BONUS_ZONES_DAT_FILE & ", el sistema queda deshabilitado")
        Exit Sub
    End If
    Randomize timer
    ReDim m_Slots(1 To m_SlotCount) As t_BonusSlot
    For slotIndex = 1 To m_SlotCount
        Call ScheduleNextZone(slotIndex)
    Next slotIndex
    ' El primer lugar espera menos, para que haya una zona poco despues de arrancar
    m_Slots(1).NextChange = DateAdd("n", RandomNumber(m_FirstWaitRange.MinValue, m_FirstWaitRange.MaxValue), Now)
    m_MapCount = NumMaps
    Call RebuildMapLookup
    m_Enabled = True
    Exit Sub
LoadBonusZones_Err:
    m_Enabled = False
    m_MapCount = 0
    Call TraceError(Err.Number, Err.Description, "modBonusZones.LoadBonusZones", Erl)
End Sub

Public Sub ProcessBonusZonesMinute()
    On Error GoTo ProcessBonusZonesMinute_Err
    Dim slotIndex As Integer
    If Not m_Enabled Then Exit Sub
    For slotIndex = 1 To m_SlotCount
        If GetRemainingMinutes(slotIndex) <= 0 Then
            If m_Slots(slotIndex).zoneIndex = 0 Then
                Call StartRandomZone(slotIndex)
            Else
                Call EndZone(slotIndex)
            End If
        ElseIf m_Slots(slotIndex).zoneIndex > 0 Then
            m_Slots(slotIndex).MinutesToReminder = m_Slots(slotIndex).MinutesToReminder - 1
            If m_Slots(slotIndex).MinutesToReminder <= 0 Then
                m_Slots(slotIndex).MinutesToReminder = m_ReminderMinutes
                Call BroadcastZoneMessage(GetRewardMessageId(slotIndex, MSG_BONUS_ZONE_REMINDER, MSG_BONUS_ZONE_REMINDER_EXP, MSG_BONUS_ZONE_REMINDER_GOLD), BuildZoneInfo(slotIndex))
            End If
        End If
    Next slotIndex
    Exit Sub
ProcessBonusZonesMinute_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ProcessBonusZonesMinute", Erl)
End Sub

Public Function ApplyZoneExpBonus(ByVal mapIndex As Integer, ByVal baseExp As Double) As Double
    On Error GoTo ApplyZoneExpBonus_Err
    Dim slotIndex As Integer
    ApplyZoneExpBonus = baseExp
    If mapIndex < 1 Or mapIndex > m_MapCount Then Exit Function
    slotIndex = m_MapSlot(mapIndex)
    If slotIndex = 0 Then Exit Function
    ApplyZoneExpBonus = baseExp + baseExp * m_Slots(slotIndex).ExpBonus / PERCENT_BASE
    Exit Function
ApplyZoneExpBonus_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ApplyZoneExpBonus", Erl)
End Function

Public Function GetZoneExpBonus(ByVal mapIndex As Integer) As Long
    On Error GoTo GetZoneExpBonus_Err
    Dim slotIndex As Integer
    If mapIndex < 1 Or mapIndex > m_MapCount Then Exit Function
    slotIndex = m_MapSlot(mapIndex)
    If slotIndex = 0 Then Exit Function
    GetZoneExpBonus = m_Slots(slotIndex).ExpBonus
    Exit Function
GetZoneExpBonus_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.GetZoneExpBonus", Erl)
End Function

Public Sub SendZoneBonusToUser(ByVal UserIndex As Integer, ByVal mapIndex As Integer)
    On Error GoTo SendZoneBonusToUser_Err
    Call SendData(SendTarget.ToIndex, UserIndex, PrepareUpdateCharValue(0, e_CharValue.eZoneBonus, GetPackedZoneBonus(mapIndex)))
    Exit Sub
SendZoneBonusToUser_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.SendZoneBonusToUser", Erl)
End Sub

' Al cambiar de mapa, solo envia si el bonus es distinto
Public Sub SendZoneBonusTransition(ByVal UserIndex As Integer, ByVal oldMapIndex As Integer, ByVal newMapIndex As Integer)
    On Error GoTo SendZoneBonusTransition_Err
    If GetPackedZoneBonus(oldMapIndex) = GetPackedZoneBonus(newMapIndex) Then Exit Sub
    Call SendZoneBonusToUser(UserIndex, newMapIndex)
    Exit Sub
SendZoneBonusTransition_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.SendZoneBonusTransition", Erl)
End Sub

Public Sub NotifyActiveZonesOnLogin(ByVal UserIndex As Integer)
    On Error GoTo NotifyActiveZonesOnLogin_Err
    Dim slotIndex As Integer
    If Not m_Enabled Then Exit Sub
    For slotIndex = 1 To m_SlotCount
        If m_Slots(slotIndex).zoneIndex > 0 Then
            Call SendZoneMapMarkers(UserIndex, m_Slots(slotIndex).zoneIndex)
            Call WriteLocaleMsg(UserIndex, GetRewardMessageId(slotIndex, MSG_BONUS_ZONE_REMINDER, MSG_BONUS_ZONE_REMINDER_EXP, MSG_BONUS_ZONE_REMINDER_GOLD), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_BONUS_ZONE, BuildZoneInfo(slotIndex))
        End If
    Next slotIndex
    Exit Sub
NotifyActiveZonesOnLogin_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.NotifyActiveZonesOnLogin", Erl)
End Sub

Private Function GetPackedZoneBonus(ByVal mapIndex As Integer) As Long
    On Error GoTo GetPackedZoneBonus_Err
    Dim slotIndex As Integer
    If mapIndex < 1 Or mapIndex > m_MapCount Then Exit Function
    slotIndex = m_MapSlot(mapIndex)
    If slotIndex = 0 Then Exit Function
    GetPackedZoneBonus = m_Slots(slotIndex).ExpBonus * ZONE_BONUS_PACK_FACTOR + m_Slots(slotIndex).GoldBonus
    Exit Function
GetPackedZoneBonus_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.GetPackedZoneBonus", Erl)
End Function

' Avisa el estado actual a los usuarios que estan en los mapas de la zona
Private Sub BroadcastZoneBonusState(ByVal zoneIndex As Integer)
    On Error GoTo BroadcastZoneBonusState_Err
    Dim mapPosition As Integer
    Dim MapNumber   As Integer
    For mapPosition = 1 To m_Zones(zoneIndex).MapCount
        MapNumber = m_Zones(zoneIndex).maps(mapPosition)
        Call SendData(SendTarget.ToMap, MapNumber, PrepareUpdateCharValue(0, e_CharValue.eZoneBonus, GetPackedZoneBonus(MapNumber)))
        Call SendData(SendTarget.ToAll, 0, PrepareUpdateCharValue(0, e_CharValue.eZoneBonusMap, GetMapMarkerValue(mapNumber)))
    Next mapPosition
    Exit Sub
BroadcastZoneBonusState_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.BroadcastZoneBonusState", Erl)
End Sub

' Marca para el mapa del mundo: numero positivo si tiene bonus, negativo si ya no
Private Function GetMapMarkerValue(ByVal mapNumber As Integer) As Long
    On Error GoTo GetMapMarkerValue_Err
    GetMapMarkerValue = -CLng(mapNumber)
    If GetPackedZoneBonus(mapNumber) > 0 Then GetMapMarkerValue = mapNumber
    Exit Function
GetMapMarkerValue_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.GetMapMarkerValue", Erl)
End Function

Private Sub SendZoneMapMarkers(ByVal UserIndex As Integer, ByVal zoneIndex As Integer)
    On Error GoTo SendZoneMapMarkers_Err
    Dim mapPosition As Integer
    For mapPosition = 1 To m_Zones(zoneIndex).MapCount
        Call SendData(SendTarget.ToIndex, UserIndex, PrepareUpdateCharValue(0, e_CharValue.eZoneBonusMap, GetMapMarkerValue(m_Zones(zoneIndex).maps(mapPosition))))
    Next mapPosition
    Exit Sub
SendZoneMapMarkers_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.SendZoneMapMarkers", Erl)
End Sub

' Redondea el bonus hacia arriba, para que un NPC con poco oro sume al menos 1 moneda
Public Function ApplyZoneGoldBonus(ByVal mapIndex As Integer, ByVal baseGold As Long) As Long
    On Error GoTo ApplyZoneGoldBonus_Err
    Dim slotIndex As Integer
    ApplyZoneGoldBonus = baseGold
    If mapIndex < 1 Or mapIndex > m_MapCount Then Exit Function
    slotIndex = m_MapSlot(mapIndex)
    If slotIndex = 0 Then Exit Function
    ApplyZoneGoldBonus = baseGold - Int(-(CDbl(baseGold) * m_Slots(slotIndex).GoldBonus / PERCENT_BASE))
    Exit Function
ApplyZoneGoldBonus_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ApplyZoneGoldBonus", Erl)
End Function

' Devuelve False si el texto no es un comando de zonas
Public Function HandleBonusZoneCommand(ByVal UserIndex As Integer, ByVal commandText As String) As Boolean
    On Error GoTo HandleBonusZoneCommand_Err
    Dim argumentText As String
    If commandText <> GM_COMMAND_LIST And Left$(commandText, Len(GM_COMMAND_ZONE)) <> GM_COMMAND_ZONE Then Exit Function
    HandleBonusZoneCommand = True
    If Not m_Enabled Then
        Call WriteLocaleMsg(UserIndex, MSG_BONUS_ZONE_DISABLED, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_BONUS_ZONE)
        Exit Function
    End If
    If commandText = GM_COMMAND_LIST Then
        Call SendZoneStatus(UserIndex)
        Exit Function
    End If
    argumentText = Trim$(mid$(commandText, Len(GM_COMMAND_ZONE) + 1))
    If Left$(argumentText, Len(GM_COMMAND_OFF)) = GM_COMMAND_OFF Then
        Call ForceEndZone(UserIndex, Trim$(mid$(argumentText, Len(GM_COMMAND_OFF) + 1)))
    Else
        Call ForceStartZone(UserIndex, argumentText)
    End If
    Exit Function
HandleBonusZoneCommand_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.HandleBonusZoneCommand", Erl)
End Function

Private Function LoadBonusSettings(ByVal IniFile As clsIniManager) As Boolean
    On Error GoTo LoadBonusSettings_Err
    m_SlotCount = val(IniFile.GetValue("INIT", "MaxZonasActivas"))
    m_TierCount = val(IniFile.GetValue("INIT", "NumFranjas"))
    m_ZoneCount = val(IniFile.GetValue("INIT", "NumZonas"))
    m_ReminderMinutes = val(IniFile.GetValue("INIT", "MinutosAviso"))
    If m_SlotCount < 1 Or m_TierCount < 1 Or m_ZoneCount < 1 Or m_ReminderMinutes < 1 Then Exit Function
    If Not ReadRange(IniFile, "DuracionMinima", "DuracionMaxima", m_DurationRange) Then Exit Function
    If Not ReadRange(IniFile, "EsperaMinima", "EsperaMaxima", m_WaitRange) Then Exit Function
    If Not ReadRange(IniFile, "EsperaInicialMinima", "EsperaInicialMaxima", m_FirstWaitRange) Then Exit Function
    If Not ReadRange(IniFile, "ExpBonusMinimo", "ExpBonusMaximo", m_ExpRange) Then Exit Function
    If Not ReadRange(IniFile, "OroBonusMinimo", "OroBonusMaximo", m_GoldRange) Then Exit Function
    m_BothChance = val(IniFile.GetValue("INIT", "ProbExpYOro"))
    m_ExpOnlyChance = val(IniFile.GetValue("INIT", "ProbSoloExp"))
    m_GoldOnlyChance = val(IniFile.GetValue("INIT", "ProbSoloOro"))
    If m_BothChance < 0 Or m_ExpOnlyChance < 0 Or m_GoldOnlyChance < 0 Then Exit Function
    If m_BothChance + m_ExpOnlyChance + m_GoldOnlyChance < 1 Then Exit Function
    LoadBonusSettings = True
    Exit Function
LoadBonusSettings_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.LoadBonusSettings", Erl)
End Function

Private Function ReadRange(ByVal IniFile As clsIniManager, ByVal minKey As String, ByVal maxKey As String, ByRef targetRange As t_BonusRange) As Boolean
    On Error GoTo ReadRange_Err
    targetRange.MinValue = val(IniFile.GetValue("INIT", minKey))
    targetRange.MaxValue = val(IniFile.GetValue("INIT", maxKey))
    ReadRange = (targetRange.MinValue > 0 And targetRange.MinValue <= targetRange.MaxValue)
    Exit Function
ReadRange_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ReadRange", Erl)
End Function

Private Sub LoadBonusTiers(ByVal IniFile As clsIniManager)
    On Error GoTo LoadBonusTiers_Err
    Dim tierIndex As Integer
    ReDim m_Tiers(1 To m_TierCount) As t_BonusTier
    For tierIndex = 1 To m_TierCount
        m_Tiers(tierIndex).MinLevel = val(IniFile.GetValue("FRANJA" & tierIndex, "NivelMin"))
        m_Tiers(tierIndex).MaxLevel = val(IniFile.GetValue("FRANJA" & tierIndex, "NivelMax"))
    Next tierIndex
    Exit Sub
LoadBonusTiers_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.LoadBonusTiers", Erl)
End Sub

' Una zona invalida queda con TierIndex = 0 y nunca se sortea. Devuelve True si hay al menos una valida
Private Function LoadBonusZoneList(ByVal IniFile As clsIniManager) As Boolean
    On Error GoTo LoadBonusZoneList_Err
    Dim zoneIndex As Integer
    Dim tierIndex As Integer
    ReDim m_Zones(1 To m_ZoneCount) As t_BonusZone
    For zoneIndex = 1 To m_ZoneCount
        m_Zones(zoneIndex).ZoneName = Trim$(IniFile.GetValue("ZONA" & zoneIndex, "Nombre"))
        m_Zones(zoneIndex).NeedsUnderworld = (val(IniFile.GetValue("ZONA" & zoneIndex, "RequiereInframundo")) = 1)
        tierIndex = val(IniFile.GetValue("ZONA" & zoneIndex, "Franja"))
        Call LoadZoneMaps(zoneIndex, IniFile.GetValue("ZONA" & zoneIndex, "Mapas"))
        If LenB(m_Zones(zoneIndex).ZoneName) = 0 Or tierIndex < 1 Or tierIndex > m_TierCount Or m_Zones(zoneIndex).MapCount = 0 Then
            Call LogError("modBonusZones: ZONA" & zoneIndex & " invalida (nombre, franja o mapas), no se usa")
        Else
            m_Zones(zoneIndex).tierIndex = tierIndex
            m_Tiers(tierIndex).ZoneCount = m_Tiers(tierIndex).ZoneCount + 1
            Call CheckZoneMapLevels(zoneIndex)
            LoadBonusZoneList = True
        End If
    Next zoneIndex
    Exit Function
LoadBonusZoneList_Err:
    LoadBonusZoneList = False
    Call TraceError(Err.Number, Err.Description, "modBonusZones.LoadBonusZoneList", Erl)
End Function

Private Sub LoadZoneMaps(ByVal zoneIndex As Integer, ByVal mapListText As String)
    On Error GoTo LoadZoneMaps_Err
    Dim mapTexts() As String
    Dim textIndex  As Long
    Dim MapNumber  As Long
    mapTexts = Split(mapListText, ",")
    If UBound(mapTexts) < 0 Then Exit Sub
    With m_Zones(zoneIndex)
        ReDim .maps(1 To UBound(mapTexts) + 1) As Integer
        For textIndex = 0 To UBound(mapTexts)
            MapNumber = val(Trim$(mapTexts(textIndex)))
            If MapNumber < 1 Or MapNumber > NumMaps Then
                Call LogError("modBonusZones: mapa invalido en ZONA" & zoneIndex & ": " & mapTexts(textIndex))
            Else
                .MapCount = .MapCount + 1
                .maps(.MapCount) = MapNumber
            End If
        Next textIndex
    End With
    Exit Sub
LoadZoneMaps_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.LoadZoneMaps", Erl)
End Sub

' Solo avisa en el log: no excluye mapas
Private Sub CheckZoneMapLevels(ByVal zoneIndex As Integer)
    On Error GoTo CheckZoneMapLevels_Err
    Dim mapPosition As Integer
    Dim MapNumber   As Integer
    Dim tierIndex   As Integer
    Dim isMismatch  As Boolean
    tierIndex = m_Zones(zoneIndex).tierIndex
    For mapPosition = 1 To m_Zones(zoneIndex).MapCount
        MapNumber = m_Zones(zoneIndex).maps(mapPosition)
        isMismatch = (MapInfo(MapNumber).MinLevel > m_Tiers(tierIndex).MinLevel)
        If MapInfo(MapNumber).MaxLevel > 0 Then
            If m_Tiers(tierIndex).MaxLevel = 0 Or MapInfo(MapNumber).MaxLevel < m_Tiers(tierIndex).MaxLevel Then isMismatch = True
        End If
        If isMismatch Then
            Call LogInfoServidor("Zonas bonus: el mapa " & MapNumber & " (nivel min " & MapInfo(MapNumber).MinLevel & ", max " & MapInfo(MapNumber).MaxLevel & ") no corresponde a la franja " & GetTierLevelText(tierIndex) & " de " & m_Zones(zoneIndex).ZoneName)
        End If
    Next mapPosition
    Exit Sub
CheckZoneMapLevels_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.CheckZoneMapLevels", Erl)
End Sub

Private Sub StartRandomZone(ByVal slotIndex As Integer)
    On Error GoTo StartRandomZone_Err
    Dim availableTiers() As Integer
    Dim availableCount   As Integer
    Dim tierIndex        As Integer
    ReDim availableTiers(1 To m_TierCount) As Integer
    For tierIndex = 1 To m_TierCount
        If m_Tiers(tierIndex).ZoneCount > 0 Then
            If Not IsTierActive(tierIndex) And HasAvailableZone(tierIndex) Then
                availableCount = availableCount + 1
                availableTiers(availableCount) = tierIndex
            End If
        End If
    Next tierIndex
    If availableCount = 0 Then
        Call ScheduleNextZone(slotIndex)
        Exit Sub
    End If
    tierIndex = availableTiers(RandomNumber(1, availableCount))
    Call ActivateZone(slotIndex, PickZoneFromTier(tierIndex))
    Exit Sub
StartRandomZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.StartRandomZone", Erl)
End Sub

' No repite la ultima zona de la franja, salvo que sea la unica
Private Function PickZoneFromTier(ByVal tierIndex As Integer) As Integer
    On Error GoTo PickZoneFromTier_Err
    Dim candidateZones() As Integer
    Dim candidateCount   As Integer
    Dim zoneIndex        As Integer
    ReDim candidateZones(1 To m_ZoneCount) As Integer
    For zoneIndex = 1 To m_ZoneCount
        If m_Zones(zoneIndex).tierIndex = tierIndex And zoneIndex <> m_Tiers(tierIndex).LastZoneIndex And IsZoneAvailable(zoneIndex) Then
            candidateCount = candidateCount + 1
            candidateZones(candidateCount) = zoneIndex
        End If
    Next zoneIndex
    If candidateCount = 0 Then
        PickZoneFromTier = m_Tiers(tierIndex).LastZoneIndex
    Else
        PickZoneFromTier = candidateZones(RandomNumber(1, candidateCount))
    End If
    Exit Function
PickZoneFromTier_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.PickZoneFromTier", Erl)
End Function

' Duracion maxima posible ahora: si depende del Inframundo, no supera lo que falta para el cierre
Private Function GetMaxZoneDuration(ByVal zoneIndex As Integer) As Long
    On Error GoTo GetMaxZoneDuration_Err
    Dim minutesLeft As Long
    GetMaxZoneDuration = m_DurationRange.MaxValue
    If Not m_Zones(zoneIndex).NeedsUnderworld Then Exit Function
    minutesLeft = GetUnderworldOpenMinutesLeft()
    If minutesLeft < GetMaxZoneDuration Then GetMaxZoneDuration = minutesLeft
    Exit Function
GetMaxZoneDuration_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.GetMaxZoneDuration", Erl)
End Function

Private Function IsZoneAvailable(ByVal zoneIndex As Integer) As Boolean
    On Error GoTo IsZoneAvailable_Err
    IsZoneAvailable = (GetMaxZoneDuration(zoneIndex) >= m_DurationRange.MinValue)
    Exit Function
IsZoneAvailable_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.IsZoneAvailable", Erl)
End Function

Private Function HasAvailableZone(ByVal tierIndex As Integer) As Boolean
    On Error GoTo HasAvailableZone_Err
    Dim zoneIndex As Integer
    For zoneIndex = 1 To m_ZoneCount
        If m_Zones(zoneIndex).tierIndex = tierIndex Then
            If IsZoneAvailable(zoneIndex) Then
                HasAvailableZone = True
                Exit Function
            End If
        End If
    Next zoneIndex
    Exit Function
HasAvailableZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.HasAvailableZone", Erl)
End Function

Private Sub ActivateZone(ByVal slotIndex As Integer, ByVal zoneIndex As Integer)
    On Error GoTo ActivateZone_Err
    If zoneIndex < 1 Then Exit Sub
    With m_Slots(slotIndex)
        .zoneIndex = zoneIndex
        Call RollZoneRewards(slotIndex)
        .NextChange = DateAdd("n", RandomNumber(m_DurationRange.MinValue, GetMaxZoneDuration(zoneIndex)), Now)
        .MinutesToReminder = m_ReminderMinutes
        m_Tiers(m_Zones(zoneIndex).tierIndex).LastZoneIndex = zoneIndex
        Call RebuildMapLookup
        Call BroadcastZoneBonusState(zoneIndex)
        Call BroadcastZoneMessage(GetRewardMessageId(slotIndex, MSG_BONUS_ZONE_STARTED, MSG_BONUS_ZONE_STARTED_EXP, MSG_BONUS_ZONE_STARTED_GOLD), BuildZoneInfo(slotIndex))
        Call LogInfoServidor("Zonas bonus: inicia " & m_Zones(zoneIndex).ZoneName & ", exp +" & .ExpBonus & "%, oro +" & .GoldBonus & "%, hasta " & Format$(.NextChange, STATE_DATE_FORMAT))
    End With
    Exit Sub
ActivateZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ActivateZone", Erl)
End Sub

' Sortea el tipo de bonus (exp y oro, solo exp o solo oro) y despues cada porcentaje
Private Sub RollZoneRewards(ByVal slotIndex As Integer)
    On Error GoTo RollZoneRewards_Err
    Dim rewardRoll As Long
    rewardRoll = RandomNumber(1, m_BothChance + m_ExpOnlyChance + m_GoldOnlyChance)
    With m_Slots(slotIndex)
        .ExpBonus = 0
        .GoldBonus = 0
        If rewardRoll <= m_BothChance + m_ExpOnlyChance Then .ExpBonus = RandomNumber(m_ExpRange.MinValue, m_ExpRange.MaxValue)
        If rewardRoll <= m_BothChance Or rewardRoll > m_BothChance + m_ExpOnlyChance Then .GoldBonus = RandomNumber(m_GoldRange.MinValue, m_GoldRange.MaxValue)
    End With
    Exit Sub
RollZoneRewards_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.RollZoneRewards", Erl)
End Sub

Private Function GetRewardMessageId(ByVal slotIndex As Integer, ByVal bothMessageId As Integer, ByVal expMessageId As Integer, ByVal goldMessageId As Integer) As Integer
    On Error GoTo GetRewardMessageId_Err
    GetRewardMessageId = bothMessageId
    If m_Slots(slotIndex).GoldBonus = 0 Then
        GetRewardMessageId = expMessageId
    ElseIf m_Slots(slotIndex).ExpBonus = 0 Then
        GetRewardMessageId = goldMessageId
    End If
    Exit Function
GetRewardMessageId_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.GetRewardMessageId", Erl)
End Function

Private Sub EndZone(ByVal slotIndex As Integer)
    On Error GoTo EndZone_Err
    Dim endedZoneName  As String
    Dim endedZoneIndex As Integer
    endedZoneIndex = m_Slots(slotIndex).zoneIndex
    endedZoneName = m_Zones(endedZoneIndex).ZoneName
    Call ScheduleNextZone(slotIndex)
    Call RebuildMapLookup
    Call BroadcastZoneBonusState(endedZoneIndex)
    Call BroadcastZoneMessage(MSG_BONUS_ZONE_ENDED, endedZoneName)
    Call LogInfoServidor("Zonas bonus: termina " & endedZoneName)
    Exit Sub
EndZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.EndZone", Erl)
End Sub

Private Sub ScheduleNextZone(ByVal slotIndex As Integer)
    On Error GoTo ScheduleNextZone_Err
    With m_Slots(slotIndex)
        .zoneIndex = 0
        .ExpBonus = 0
        .GoldBonus = 0
        .NextChange = DateAdd("n", RandomNumber(m_WaitRange.MinValue, m_WaitRange.MaxValue), Now)
    End With
    Exit Sub
ScheduleNextZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ScheduleNextZone", Erl)
End Sub

Private Sub RebuildMapLookup()
    On Error GoTo RebuildMapLookup_Err
    Dim slotIndex   As Integer
    Dim zoneIndex   As Integer
    Dim mapPosition As Integer
    ReDim m_MapSlot(1 To NumMaps) As Integer
    For slotIndex = 1 To m_SlotCount
        zoneIndex = m_Slots(slotIndex).zoneIndex
        If zoneIndex > 0 Then
            For mapPosition = 1 To m_Zones(zoneIndex).MapCount
                m_MapSlot(m_Zones(zoneIndex).maps(mapPosition)) = slotIndex
            Next mapPosition
        End If
    Next slotIndex
    Exit Sub
RebuildMapLookup_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.RebuildMapLookup", Erl)
End Sub

Private Function IsTierActive(ByVal tierIndex As Integer) As Boolean
    On Error GoTo IsTierActive_Err
    Dim slotIndex As Integer
    For slotIndex = 1 To m_SlotCount
        If m_Slots(slotIndex).zoneIndex > 0 Then
            If m_Zones(m_Slots(slotIndex).zoneIndex).tierIndex = tierIndex Then
                IsTierActive = True
                Exit Function
            End If
        End If
    Next slotIndex
    Exit Function
IsTierActive_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.IsTierActive", Erl)
End Function

' Con zoneIndex = 0 devuelve el primer lugar libre. Devuelve 0 si no encuentra
Private Function FindSlotByZone(ByVal zoneIndex As Integer) As Integer
    On Error GoTo FindSlotByZone_Err
    Dim slotIndex As Integer
    For slotIndex = 1 To m_SlotCount
        If m_Slots(slotIndex).zoneIndex = zoneIndex Then
            FindSlotByZone = slotIndex
            Exit Function
        End If
    Next slotIndex
    Exit Function
FindSlotByZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.FindSlotByZone", Erl)
End Function

' Redondea al minuto mas cercano, porque el timer no es exacto
Private Function GetRemainingMinutes(ByVal slotIndex As Integer) As Long
    On Error GoTo GetRemainingMinutes_Err
    GetRemainingMinutes = (DateDiff("s", Now, m_Slots(slotIndex).NextChange) + SECONDS_PER_MINUTE \ 2) \ SECONDS_PER_MINUTE
    Exit Function
GetRemainingMinutes_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.GetRemainingMinutes", Erl)
End Function

Private Function GetTierLevelText(ByVal tierIndex As Integer) As String
    On Error GoTo GetTierLevelText_Err
    If m_Tiers(tierIndex).MaxLevel > 0 Then
        GetTierLevelText = m_Tiers(tierIndex).MinLevel & "-" & m_Tiers(tierIndex).MaxLevel
    Else
        GetTierLevelText = m_Tiers(tierIndex).MinLevel & "+"
    End If
    Exit Function
GetTierLevelText_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.GetTierLevelText", Erl)
End Function

Private Function BuildZoneInfo(ByVal slotIndex As Integer) As String
    On Error GoTo BuildZoneInfo_Err
    Dim separator As String
    separator = Chr$(172)
    With m_Slots(slotIndex)
        BuildZoneInfo = m_Zones(.zoneIndex).ZoneName & separator & .ExpBonus & separator & .GoldBonus & separator & GetRemainingMinutes(slotIndex)
    End With
    Exit Function
BuildZoneInfo_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.BuildZoneInfo", Erl)
End Function

Private Sub BroadcastZoneMessage(ByVal messageId As Integer, ByVal messageParameters As String)
    On Error GoTo BroadcastZoneMessage_Err
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(messageId, messageParameters, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_BONUS_ZONE))
    Exit Sub
BroadcastZoneMessage_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.BroadcastZoneMessage", Erl)
End Sub

Private Sub SendZoneStatus(ByVal UserIndex As Integer)
    On Error GoTo SendZoneStatus_Err
    Dim slotIndex As Integer
    Dim separator As String
    separator = Chr$(172)
    For slotIndex = 1 To m_SlotCount
        If m_Slots(slotIndex).zoneIndex > 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_BONUS_ZONE_STATUS_ACTIVE, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_BONUS_ZONE, slotIndex & separator & m_Slots(slotIndex).zoneIndex & separator & BuildZoneInfo(slotIndex))
        Else
            Call WriteLocaleMsg(UserIndex, MSG_BONUS_ZONE_STATUS_WAITING, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_BONUS_ZONE, slotIndex & separator & GetRemainingMinutes(slotIndex))
        End If
    Next slotIndex
    Exit Sub
SendZoneStatus_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.SendZoneStatus", Erl)
End Sub

' Devuelve 0 si el numero no corresponde a una zona valida
Private Function ParseZoneIndex(ByVal zoneText As String) As Integer
    On Error GoTo ParseZoneIndex_Err
    Dim zoneNumber As Double
    zoneNumber = val(zoneText)
    If zoneNumber < 1 Or zoneNumber > m_ZoneCount Then Exit Function
    If m_Zones(Int(zoneNumber)).tierIndex = 0 Then Exit Function
    ParseZoneIndex = Int(zoneNumber)
    Exit Function
ParseZoneIndex_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ParseZoneIndex", Erl)
End Function

Private Sub ForceStartZone(ByVal UserIndex As Integer, ByVal zoneText As String)
    On Error GoTo ForceStartZone_Err
    Dim zoneIndex As Integer
    Dim slotIndex As Integer
    Dim canStart  As Boolean
    zoneIndex = ParseZoneIndex(zoneText)
    slotIndex = FindSlotByZone(0)
    If zoneIndex > 0 And slotIndex > 0 Then canStart = (Not IsTierActive(m_Zones(zoneIndex).tierIndex)) And IsZoneAvailable(zoneIndex)
    If Not canStart Then
        Call WriteLocaleMsg(UserIndex, MSG_BONUS_ZONE_CANNOT_START, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_BONUS_ZONE, zoneText)
        Exit Sub
    End If
    Call ActivateZone(slotIndex, zoneIndex)
    Call LogGM(GetUserRealName(UserIndex), "Encendió la zona con bonus " & zoneIndex & " (" & m_Zones(zoneIndex).ZoneName & ").")
    Exit Sub
ForceStartZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ForceStartZone", Erl)
End Sub

Private Sub ForceEndZone(ByVal UserIndex As Integer, ByVal zoneText As String)
    On Error GoTo ForceEndZone_Err
    Dim zoneIndex As Integer
    Dim slotIndex As Integer
    zoneIndex = ParseZoneIndex(zoneText)
    If zoneIndex > 0 Then slotIndex = FindSlotByZone(zoneIndex)
    If slotIndex = 0 Then
        Call WriteLocaleMsg(UserIndex, MSG_BONUS_ZONE_NOT_ACTIVE, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_BONUS_ZONE, zoneText)
        Exit Sub
    End If
    Call EndZone(slotIndex)
    Call LogGM(GetUserRealName(UserIndex), "Apagó la zona con bonus " & zoneIndex & " (" & m_Zones(zoneIndex).ZoneName & ").")
    Exit Sub
ForceEndZone_Err:
    Call TraceError(Err.Number, Err.Description, "modBonusZones.ForceEndZone", Erl)
End Sub
