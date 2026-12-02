Attribute VB_Name = "ModStreamer"
Option Explicit

Private Const STREAMER_PLATFORM_TWITCH As Byte = 1
Private Const STREAMER_PLATFORM_KICK As Byte = 2
Private Const STREAMER_REQUEST_TTL_SECONDS As Long = 604800
Private Const STREAMER_COMMAND_COOLDOWN_SECONDS As Single = 2

Private Type tStreamerGuid
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Declare Function CoCreateGuid Lib "ole32.dll" (ByRef guid As tStreamerGuid) As Long

Public Sub HandleStreamerCommand(ByVal UserIndex As Integer, ByVal CommandText As String)
    On Error GoTo HandleStreamerCommand_Err

    Dim arguments() As String
    Dim command As String
    Dim currentTime As Single
    Dim elapsedTime As Single

    CommandText = Trim$(CommandText)
    currentTime = Timer()

    With UserList(UserIndex)
        If .StreamerCommandLastAt > 0 Then
            elapsedTime = currentTime - .StreamerCommandLastAt
            If elapsedTime < 0 Then elapsedTime = elapsedTime + 86400
            If elapsedTime < STREAMER_COMMAND_COOLDOWN_SECONDS Then
                Call WriteConsoleMsg(UserIndex, "Espera un momento antes de volver a usar /streamer.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
        End If
        .StreamerCommandLastAt = currentTime
    End With

    If LenB(CommandText) = 0 Then
        Call ShowStreamerHelp(UserIndex)
        Call ShowStreamerStatus(UserIndex)
        Exit Sub
    End If

    arguments = Split(CommandText, " ")
    command = LCase$(arguments(0))

    Select Case command
        Case "twitch", "kick"
            If UBound(arguments) <> 1 Then
                Call WriteConsoleMsg(UserIndex, "Uso: /streamer " & command & " <canal>", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If

            Call RequestStreamerLink(UserIndex, command, arguments(1))

        Case "estado", "status"
            If UBound(arguments) <> 0 Then
                Call ShowStreamerHelp(UserIndex)
                Exit Sub
            End If
            Call ShowStreamerStatus(UserIndex)

        Case "cancelar"
            If UBound(arguments) <> 1 Then
                Call WriteConsoleMsg(UserIndex, "Uso: /streamer cancelar <twitch|kick>", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
            Call CancelStreamerRequest(UserIndex, arguments(1))

        Case "quitar"
            If UBound(arguments) <> 1 Then
                Call WriteConsoleMsg(UserIndex, "Uso: /streamer quitar <twitch|kick>", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
            Call RemoveStreamerLink(UserIndex, arguments(1))

        Case "pendientes"
            If UBound(arguments) <> 0 Then
                Call ShowStreamerHelp(UserIndex)
                Exit Sub
            End If
            Call ListPendingStreamerRequests(UserIndex)

        Case "aprobar", "rechazar"
            If UBound(arguments) <> 2 Then
                Call WriteConsoleMsg(UserIndex, "Uso GM: /streamer " & command & " <nick> <twitch|kick>", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
                Exit Sub
            End If
            Call ReviewStreamerRequest(UserIndex, command, arguments(1), arguments(2))

        Case Else
            Call ShowStreamerHelp(UserIndex)
    End Select

    Exit Sub

HandleStreamerCommand_Err:
    Call TraceError(Err.Number, Err.Description, "ModStreamer.HandleStreamerCommand", Erl)
    Call WriteConsoleMsg(UserIndex, "No se pudo procesar el comando /streamer. Intenta nuevamente.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
End Sub

Public Sub EnsureStreamerBadgeFlagsLoaded(ByVal UserIndex As Integer)
    On Error GoTo EnsureStreamerBadgeFlagsLoaded_Err

    With UserList(UserIndex)
        If .StreamerFlagsLoaded And .StreamerFlagsAccountID = .AccountID Then Exit Sub

        If .AccountID <= 0 Then
            .StreamerFlags = 0
        Else
            .StreamerFlags = GetAccountStreamerFlags(.AccountID)
        End If

        .StreamerFlagsAccountID = .AccountID
        .StreamerFlagsLoaded = True
    End With

    Exit Sub

EnsureStreamerBadgeFlagsLoaded_Err:
    Dim errorNumber As Long
    Dim errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    Call TraceError(errorNumber, errorDescription, "ModStreamer.EnsureStreamerBadgeFlagsLoaded", Erl)
    Call Err.Raise(errorNumber, "ModStreamer.EnsureStreamerBadgeFlagsLoaded", errorDescription)
End Sub

Public Function GetAccountStreamerDescription(ByVal AccountID As Long) As String
    On Error GoTo GetAccountStreamerDescription_Err

    Dim RS As ADODB.Recordset
    Dim channelUrl As String

    If AccountID <= 0 Then Exit Function

    Set RS = Query("SELECT platform, channel_name FROM account_streamer_link WHERE account_id = ? AND is_verified = 1 ORDER BY platform;", AccountID)
    If RS Is Nothing Then
        Call Err.Raise(vbObjectError + 2102, "ModStreamer.GetAccountStreamerDescription", "Unable to load verified streamer channels.")
    End If

    Do While Not RS.EOF
        channelUrl = GetStreamerChannelUrl(CByte(RS!platform), CStr(RS!channel_name))
        If LenB(channelUrl) > 0 Then
            If LenB(GetAccountStreamerDescription) > 0 Then GetAccountStreamerDescription = GetAccountStreamerDescription & " | "
            GetAccountStreamerDescription = GetAccountStreamerDescription & channelUrl
        End If
        Call RS.MoveNext
    Loop

    Call RS.Close
    Exit Function

GetAccountStreamerDescription_Err:
    Dim errorNumber As Long
    Dim errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Call TraceError(errorNumber, errorDescription, "ModStreamer.GetAccountStreamerDescription", Erl)
    Call Err.Raise(errorNumber, "ModStreamer.GetAccountStreamerDescription", errorDescription)
End Function

Private Sub ShowStreamerHelp(ByVal UserIndex As Integer)
    Call WriteConsoleMsg(UserIndex, "Vincula canales verificados con /streamer twitch <canal> o /streamer kick <canal>.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    Call WriteConsoleMsg(UserIndex, "Consulta /streamer estado; cancela con /streamer cancelar <plataforma> o desvincula con /streamer quitar <plataforma>.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    If EsGM(UserIndex) Then
        Call WriteConsoleMsg(UserIndex, "GM: /streamer pendientes, /streamer aprobar <nick> <plataforma>, /streamer rechazar <nick> <plataforma>.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    End If
End Sub

Private Sub ShowStreamerStatus(ByVal UserIndex As Integer)
    On Error GoTo ShowStreamerStatus_Err

    Dim RS As ADODB.Recordset
    Dim accountId As Long
    Dim streamerFlags As Byte

    accountId = UserList(UserIndex).AccountID
    If accountId > 0 Then
        streamerFlags = GetAccountStreamerFlags(accountId)
        Call UpdateOnlineStreamerBadges(accountId, streamerFlags)
    End If

    Set RS = Query("SELECT platform, channel_name, is_verified, requested_at < CAST(STRFTIME('%s','now') AS INTEGER) - ? AS is_expired FROM account_streamer_link WHERE account_id = ? ORDER BY platform;", STREAMER_REQUEST_TTL_SECONDS, UserList(UserIndex).AccountID)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo consultar el estado de tus canales.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    If RS.EOF Then
        Call WriteConsoleMsg(UserIndex, "No tienes canales vinculados.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    Else
        Do While Not RS.EOF
            Dim platformName As String
            platformName = GetStreamerPlatformName(CByte(RS!platform))
            If CBool(RS!is_verified) Then
                Call WriteConsoleMsg(UserIndex, platformName & ": " & CStr(RS!channel_name) & " (verificado).", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            ElseIf CBool(RS!is_expired) Then
                Call WriteConsoleMsg(UserIndex, platformName & ": " & CStr(RS!channel_name) & " (solicitud vencida; vuelve a registrarla).", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            Else
                Call WriteConsoleMsg(UserIndex, platformName & ": " & CStr(RS!channel_name) & " (pendiente de revision).", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            End If
            Call RS.MoveNext
        Loop
    End If

    Call RS.Close
    Exit Sub

ShowStreamerStatus_Err:
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Call TraceError(Err.Number, Err.Description, "ModStreamer.ShowStreamerStatus", Erl)
    Call WriteConsoleMsg(UserIndex, "No se pudo consultar el estado de tus canales.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
End Sub

Private Sub RequestStreamerLink(ByVal UserIndex As Integer, ByVal Platform As String, ByVal ChannelName As String)
    On Error GoTo RequestStreamerLink_Err

    Dim platformId As Byte
    Dim RS As ADODB.Recordset
    Dim hasExistingRequest As Boolean
    Dim verificationCode As String

    If Not TryGetStreamerPlatformId(UserIndex, Platform, platformId) Then Exit Sub

    ChannelName = LCase$(Trim$(ChannelName))
    If Not IsValidStreamerChannel(ChannelName) Then
        Call WriteConsoleMsg(UserIndex, "El canal debe tener entre 3 y 25 caracteres: letras, numeros, guion bajo o guion medio.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    If UserList(UserIndex).AccountID <= 0 Then
        Call WriteConsoleMsg(UserIndex, "Necesitas iniciar sesion en una cuenta para vincular un canal.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    If Not CleanExpiredStreamerRequests() Then
        Call WriteConsoleMsg(UserIndex, "No se pudieron limpiar solicitudes vencidas. Intenta nuevamente.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    Set RS = Query("SELECT is_verified FROM account_streamer_link WHERE account_id = ? AND platform = ?;", UserList(UserIndex).AccountID, platformId)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo guardar la solicitud. Intenta nuevamente.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    If Not RS.EOF Then
        If CBool(RS!is_verified) Then
            Call RS.Close
            Call WriteConsoleMsg(UserIndex, "Ya tienes un canal verificado en " & GetStreamerPlatformName(platformId) & ". Usa /streamer quitar " & GetStreamerPlatformName(platformId) & " antes de registrar otro.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        hasExistingRequest = True
    End If
    Call RS.Close

    Set RS = Query("SELECT account_id FROM account_streamer_link WHERE platform = ? AND channel_name = ? COLLATE NOCASE AND account_id <> ?;", platformId, ChannelName, UserList(UserIndex).AccountID)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo validar el canal. Intenta nuevamente.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If Not RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "Ese canal ya esta solicitado o vinculado a otra cuenta.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    Call RS.Close

    verificationCode = GenerateStreamerVerificationCode()

    If hasExistingRequest Then
        Set RS = Query("UPDATE account_streamer_link SET channel_name = ?, verification_code = ?, requester_name = ?, requested_at = CAST(STRFTIME('%s','now') AS INTEGER) WHERE account_id = ? AND platform = ? AND is_verified = 0;", ChannelName, verificationCode, UserList(UserIndex).name, UserList(UserIndex).AccountID, platformId)
    Else
        Set RS = Query("INSERT INTO account_streamer_link (account_id, platform, channel_name, verification_code, requester_name, requested_at, is_verified) VALUES (?, ?, ?, ?, ?, CAST(STRFTIME('%s','now') AS INTEGER), 0);", UserList(UserIndex).AccountID, platformId, ChannelName, verificationCode, UserList(UserIndex).name)
    End If

    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Set RS = Query("SELECT verification_code FROM account_streamer_link WHERE account_id = ? AND platform = ? AND channel_name = ? COLLATE NOCASE AND verification_code = ? AND is_verified = 0;", UserList(UserIndex).AccountID, platformId, ChannelName, verificationCode)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo guardar la solicitud. Intenta nuevamente.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "No se pudo guardar la solicitud. Intenta nuevamente.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    Call RS.Close

    Call WriteConsoleMsg(UserIndex, "Solicitud para " & GetStreamerPlatformName(platformId) & " guardada. Publica este codigo en la descripcion de tu canal: " & verificationCode, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    Call WriteConsoleMsg(UserIndex, "Un GM revisara el canal. El codigo vence en 7 dias; consulta /streamer estado.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    Exit Sub

RequestStreamerLink_Err:
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Call TraceError(Err.Number, Err.Description, "ModStreamer.RequestStreamerLink", Erl)
    Call WriteConsoleMsg(UserIndex, "No se pudo guardar la solicitud. Intenta nuevamente.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
End Sub

Private Sub CancelStreamerRequest(ByVal UserIndex As Integer, ByVal Platform As String)
    On Error GoTo CancelStreamerRequest_Err

    Dim platformId As Byte
    Dim RS As ADODB.Recordset
    If Not TryGetStreamerPlatformId(UserIndex, Platform, platformId) Then Exit Sub

    Set RS = Query("DELETE FROM account_streamer_link WHERE account_id = ? AND platform = ? AND is_verified = 0;", UserList(UserIndex).AccountID, platformId)
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Set RS = Query("SELECT account_id FROM account_streamer_link WHERE account_id = ? AND platform = ? AND is_verified = 0;", UserList(UserIndex).AccountID, platformId)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo cancelar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If Not RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "No se pudo cancelar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    Call RS.Close
    Call WriteConsoleMsg(UserIndex, "Si habia una solicitud pendiente, fue cancelada.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    Exit Sub

CancelStreamerRequest_Err:
    Call TraceError(Err.Number, Err.Description, "ModStreamer.CancelStreamerRequest", Erl)
    Call WriteConsoleMsg(UserIndex, "No se pudo cancelar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
End Sub

Private Sub RemoveStreamerLink(ByVal UserIndex As Integer, ByVal Platform As String)
    On Error GoTo RemoveStreamerLink_Err

    Dim platformId As Byte
    Dim streamerFlags As Byte
    Dim RS As ADODB.Recordset
    If Not TryGetStreamerPlatformId(UserIndex, Platform, platformId) Then Exit Sub

    Set RS = Query("SELECT account_id FROM account_streamer_link WHERE account_id = ? AND platform = ?;", UserList(UserIndex).AccountID, platformId)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo consultar el canal.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "No tienes un canal de " & GetStreamerPlatformName(platformId) & " vinculado.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    Call RS.Close

    streamerFlags = GetAccountStreamerFlags(UserList(UserIndex).AccountID)
    Set RS = Query("DELETE FROM account_streamer_link WHERE account_id = ? AND platform = ?;", UserList(UserIndex).AccountID, platformId)
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Set RS = Query("SELECT account_id FROM account_streamer_link WHERE account_id = ? AND platform = ?;", UserList(UserIndex).AccountID, platformId)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo quitar el canal.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If Not RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "No se pudo quitar el canal.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    Call RS.Close

    streamerFlags = streamerFlags And Not GetStreamerBadgeFlag(platformId)
    Call UpdateOnlineStreamerBadges(UserList(UserIndex).AccountID, streamerFlags)
    Call WriteConsoleMsg(UserIndex, "El canal de " & GetStreamerPlatformName(platformId) & " fue desvinculado.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    Exit Sub

RemoveStreamerLink_Err:
    Call TraceError(Err.Number, Err.Description, "ModStreamer.RemoveStreamerLink", Erl)
    Call WriteConsoleMsg(UserIndex, "No se pudo quitar el canal.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
End Sub

Private Sub ListPendingStreamerRequests(ByVal UserIndex As Integer)
    On Error GoTo ListPendingStreamerRequests_Err

    Dim RS As ADODB.Recordset

    If Not EsGM(UserIndex) Then
        Call WriteConsoleMsg(UserIndex, "No tienes permiso para revisar solicitudes de streamer.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    Set RS = Query("SELECT requester_name, platform, channel_name, verification_code FROM account_streamer_link WHERE is_verified = 0 AND requested_at >= CAST(STRFTIME('%s','now') AS INTEGER) - ? ORDER BY requested_at;", STREAMER_REQUEST_TTL_SECONDS)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudieron consultar las solicitudes.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    If RS.EOF Then
        Call WriteConsoleMsg(UserIndex, "No hay solicitudes pendientes de streamer.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    Else
        Do While Not RS.EOF
            Call WriteConsoleMsg(UserIndex, CStr(RS!requester_name) & " | " & GetStreamerPlatformName(CByte(RS!platform)) & ": " & CStr(RS!channel_name) & " | Codigo: " & CStr(RS!verification_code), e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            Call RS.MoveNext
        Loop
    End If

    Call RS.Close
    Exit Sub

ListPendingStreamerRequests_Err:
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Call TraceError(Err.Number, Err.Description, "ModStreamer.ListPendingStreamerRequests", Erl)
    Call WriteConsoleMsg(UserIndex, "No se pudieron consultar las solicitudes.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
End Sub

Private Sub ReviewStreamerRequest(ByVal UserIndex As Integer, ByVal Action As String, ByVal CharacterName As String, ByVal Platform As String)
    On Error GoTo ReviewStreamerRequest_Err

    Dim platformId As Byte
    Dim RS As ADODB.Recordset
    Dim accountId As Long
    Dim channelName As String
    Dim streamerFlags As Byte

    If Not EsGM(UserIndex) Then
        Call WriteConsoleMsg(UserIndex, "No tienes permiso para revisar solicitudes de streamer.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If

    If Not TryGetStreamerPlatformId(UserIndex, Platform, platformId) Then Exit Sub

    Set RS = Query("SELECT account_id FROM user WHERE LOWER(name) = LOWER(?) AND deleted = 0;", CharacterName)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo buscar el personaje indicado.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "No se encontro ese personaje.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    accountId = CLng(RS!account_id)
    Call RS.Close

    Set RS = Query("SELECT channel_name FROM account_streamer_link WHERE account_id = ? AND platform = ? AND is_verified = 0 AND requested_at >= CAST(STRFTIME('%s','now') AS INTEGER) - ?;", accountId, platformId, STREAMER_REQUEST_TTL_SECONDS)
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo consultar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "No hay una solicitud vigente de esa plataforma para ese personaje.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    channelName = CStr(RS!channel_name)
    Call RS.Close

    If LCase$(Action) = "aprobar" Then
        streamerFlags = GetAccountStreamerFlags(accountId)
        Set RS = Query("UPDATE account_streamer_link SET is_verified = 1, verification_code = '' WHERE account_id = ? AND platform = ? AND is_verified = 0 AND requested_at >= CAST(STRFTIME('%s','now') AS INTEGER) - ?;", accountId, platformId, STREAMER_REQUEST_TTL_SECONDS)
    Else
        Set RS = Query("DELETE FROM account_streamer_link WHERE account_id = ? AND platform = ? AND is_verified = 0 AND requested_at >= CAST(STRFTIME('%s','now') AS INTEGER) - ?;", accountId, platformId, STREAMER_REQUEST_TTL_SECONDS)
    End If

    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    If LCase$(Action) = "aprobar" Then
        Set RS = Query("SELECT is_verified FROM account_streamer_link WHERE account_id = ? AND platform = ?;", accountId, platformId)
    Else
        Set RS = Query("SELECT account_id FROM account_streamer_link WHERE account_id = ? AND platform = ?;", accountId, platformId)
    End If
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "No se pudo actualizar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    If LCase$(Action) = "aprobar" Then
        If RS.EOF Then
            Call RS.Close
            Call WriteConsoleMsg(UserIndex, "No se pudo actualizar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        If Not CBool(RS!is_verified) Then
            Call RS.Close
            Call WriteConsoleMsg(UserIndex, "No se pudo actualizar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
    ElseIf Not RS.EOF Then
        Call RS.Close
        Call WriteConsoleMsg(UserIndex, "No se pudo actualizar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    Call RS.Close

    If LCase$(Action) = "aprobar" Then
        streamerFlags = streamerFlags Or GetStreamerBadgeFlag(platformId)
        Call UpdateOnlineStreamerBadges(accountId, streamerFlags)
        Call WriteConsoleMsg(UserIndex, "Canal aprobado: " & CharacterName & " | " & GetStreamerPlatformName(platformId) & "/" & channelName, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Call LogGM(GetUserRealName(UserIndex), "Aprobo canal streamer " & GetStreamerPlatformName(platformId) & "/" & channelName & " para " & CharacterName)
    Else
        Call WriteConsoleMsg(UserIndex, "Solicitud rechazada: " & CharacterName & " | " & GetStreamerPlatformName(platformId) & "/" & channelName, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Call LogGM(GetUserRealName(UserIndex), "Rechazo solicitud streamer " & GetStreamerPlatformName(platformId) & "/" & channelName & " de " & CharacterName)
    End If
    Exit Sub

ReviewStreamerRequest_Err:
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Call TraceError(Err.Number, Err.Description, "ModStreamer.ReviewStreamerRequest", Erl)
    Call WriteConsoleMsg(UserIndex, "No se pudo revisar la solicitud.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
End Sub

Private Sub UpdateOnlineStreamerBadges(ByVal AccountID As Long, ByVal StreamerFlags As Byte)
    On Error GoTo UpdateOnlineStreamerBadges_Err

    Dim userIndex As Integer

    For userIndex = 1 To LastUser
        If UserList(userIndex).flags.UserLogged And UserList(userIndex).AccountID = AccountID Then
            UserList(userIndex).StreamerFlags = StreamerFlags
            UserList(userIndex).StreamerFlagsAccountID = AccountID
            UserList(userIndex).StreamerFlagsLoaded = True

            If UserList(userIndex).Char.charindex > 0 Then
                If UserSupportsStreamerBadges(userIndex) Then
                    Call modSendData.SendData(SendTarget.ToIndex, userIndex, PrepareMessageStreamerBadge(UserList(userIndex).Char.charindex, StreamerFlags))
                    Call modSendData.SendData(SendTarget.ToStreamerBadgeAreaButIndex, userIndex, PrepareMessageStreamerBadge( _
                            UserList(userIndex).Char.charindex, StreamerFlags))
                End If
            End If
        End If
    Next userIndex

    Exit Sub

UpdateOnlineStreamerBadges_Err:
    Dim errorNumber As Long
    Dim errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    Call TraceError(errorNumber, errorDescription, "ModStreamer.UpdateOnlineStreamerBadges", Erl)
    Call Err.Raise(errorNumber, "ModStreamer.UpdateOnlineStreamerBadges", errorDescription)
End Sub

Public Sub SendCurrentStreamerBadges(ByVal UserIndex As Integer)
    On Error GoTo SendCurrentStreamerBadges_Err

    Dim sourceIndex As Integer
    Dim map As Integer

    If Not UserSupportsStreamerBadges(UserIndex) Then Exit Sub
    If Not UserList(UserIndex).flags.UserLogged Then Exit Sub

    map = UserList(UserIndex).pos.Map
    If Not MapaValido(map) Then Exit Sub

    For sourceIndex = 1 To LastUser
        If UserList(sourceIndex).flags.UserLogged And UserList(sourceIndex).Char.charindex > 0 Then
            If UserList(sourceIndex).pos.Map = map Then
                If (UserList(UserIndex).AreasInfo.AreaReciveX And UserList(sourceIndex).AreasInfo.AreaPerteneceX) <> 0 And _
                        (UserList(UserIndex).AreasInfo.AreaReciveY And UserList(sourceIndex).AreasInfo.AreaPerteneceY) <> 0 Then
                    If UserList(sourceIndex).flags.AdminInvisible = 0 Or CanUserSeeAdminInvisible(UserIndex, sourceIndex) Then
                        Call EnsureStreamerBadgeFlagsLoaded(sourceIndex)
                        If UserList(sourceIndex).StreamerFlags <> 0 Then
                            Call modSendData.SendData(SendTarget.ToIndex, UserIndex, PrepareMessageStreamerBadge( _
                                    UserList(sourceIndex).Char.charindex, UserList(sourceIndex).StreamerFlags))
                        End If
                    End If
                End If
            End If
        End If
    Next sourceIndex

    Exit Sub

SendCurrentStreamerBadges_Err:
    Dim errorNumber As Long
    Dim errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    Call TraceError(errorNumber, errorDescription, "ModStreamer.SendCurrentStreamerBadges", Erl)
    Call Err.Raise(errorNumber, "ModStreamer.SendCurrentStreamerBadges", errorDescription)
End Sub

Private Function GetAccountStreamerFlags(ByVal AccountID As Long) As Byte
    On Error GoTo GetAccountStreamerFlags_Err

    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT platform FROM account_streamer_link WHERE account_id = ? AND is_verified = 1;", AccountID)
    If RS Is Nothing Then Call Err.Raise(vbObjectError + 2100, "ModStreamer.GetAccountStreamerFlags", "Unable to load streamer badge flags.")

    Do While Not RS.EOF
        Select Case CByte(RS!platform)
            Case STREAMER_PLATFORM_TWITCH
                GetAccountStreamerFlags = GetAccountStreamerFlags Or STREAMER_BADGE_TWITCH
            Case STREAMER_PLATFORM_KICK
                GetAccountStreamerFlags = GetAccountStreamerFlags Or STREAMER_BADGE_KICK
        End Select
        Call RS.MoveNext
    Loop

    Call RS.Close
    Exit Function

GetAccountStreamerFlags_Err:
    Dim errorNumber As Long
    Dim errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Call TraceError(errorNumber, errorDescription, "ModStreamer.GetAccountStreamerFlags", Erl)
    Call Err.Raise(errorNumber, "ModStreamer.GetAccountStreamerFlags", errorDescription)
End Function

Private Function GetStreamerBadgeFlag(ByVal PlatformID As Byte) As Byte
    Select Case PlatformID
        Case STREAMER_PLATFORM_TWITCH
            GetStreamerBadgeFlag = STREAMER_BADGE_TWITCH
        Case STREAMER_PLATFORM_KICK
            GetStreamerBadgeFlag = STREAMER_BADGE_KICK
    End Select
End Function

Private Function CleanExpiredStreamerRequests() As Boolean
    On Error GoTo CleanExpiredStreamerRequests_Err

    Dim RS As ADODB.Recordset
    Set RS = Query("DELETE FROM account_streamer_link WHERE is_verified = 0 AND requested_at < CAST(STRFTIME('%s','now') AS INTEGER) - ?;", STREAMER_REQUEST_TTL_SECONDS)
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If

    Set RS = Query("SELECT account_id FROM account_streamer_link WHERE is_verified = 0 AND requested_at < CAST(STRFTIME('%s','now') AS INTEGER) - ? LIMIT 1;", STREAMER_REQUEST_TTL_SECONDS)
    If RS Is Nothing Then Exit Function

    CleanExpiredStreamerRequests = RS.EOF
    Call RS.Close
    Exit Function

CleanExpiredStreamerRequests_Err:
    If Not RS Is Nothing Then
        If RS.State <> adStateClosed Then Call RS.Close
    End If
    Call TraceError(Err.Number, Err.Description, "ModStreamer.CleanExpiredStreamerRequests", Erl)
End Function

Private Function TryGetStreamerPlatformId(ByVal UserIndex As Integer, ByVal Platform As String, ByRef PlatformID As Byte) As Boolean
    Select Case LCase$(Trim$(Platform))
        Case "twitch"
            PlatformID = STREAMER_PLATFORM_TWITCH
            TryGetStreamerPlatformId = True
        Case "kick"
            PlatformID = STREAMER_PLATFORM_KICK
            TryGetStreamerPlatformId = True
        Case Else
            Call WriteConsoleMsg(UserIndex, "Plataforma invalida. Usa twitch o kick.", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
    End Select
End Function

Private Function GetStreamerPlatformName(ByVal PlatformID As Byte) As String
    Select Case PlatformID
        Case STREAMER_PLATFORM_TWITCH
            GetStreamerPlatformName = "Twitch"
        Case STREAMER_PLATFORM_KICK
            GetStreamerPlatformName = "Kick"
        Case Else
            GetStreamerPlatformName = "desconocida"
    End Select
End Function

Public Function GetStreamerChannelUrl(ByVal PlatformID As Byte, ByVal ChannelName As String) As String
    On Error GoTo GetStreamerChannelUrl_Err

    Dim encodedChannelName As String
    encodedChannelName = Replace(ChannelName, "-", "%2D")

    Select Case PlatformID
        Case STREAMER_PLATFORM_TWITCH
            GetStreamerChannelUrl = "https://twitch.tv/" & encodedChannelName
        Case STREAMER_PLATFORM_KICK
            GetStreamerChannelUrl = "https://kick.com/" & encodedChannelName
    End Select

    Exit Function

GetStreamerChannelUrl_Err:
    Dim errorNumber As Long
    Dim errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    Call TraceError(errorNumber, errorDescription, "ModStreamer.GetStreamerChannelUrl", Erl)
    Call Err.Raise(errorNumber, "ModStreamer.GetStreamerChannelUrl", errorDescription)
End Function

Private Function IsValidStreamerChannel(ByVal ChannelName As String) As Boolean
    Dim characterIndex As Long
    Dim characterCode As Long

    If Len(ChannelName) < 3 Or Len(ChannelName) > 25 Then Exit Function

    For characterIndex = 1 To Len(ChannelName)
        characterCode = AscW(Mid$(ChannelName, characterIndex, 1))
        If Not ((characterCode >= 48 And characterCode <= 57) Or _
                (characterCode >= 97 And characterCode <= 122) Or _
                characterCode = 95 Or characterCode = 45) Then
            Exit Function
        End If
    Next characterIndex

    IsValidStreamerChannel = True
End Function

Private Function GenerateStreamerVerificationCode() As String
    On Error GoTo GenerateStreamerVerificationCode_Err

    Dim guid As tStreamerGuid
    Dim guidText As String
    Dim byteIndex As Integer

    If CoCreateGuid(guid) <> 0 Then
        Call Err.Raise(vbObjectError + 2101, "ModStreamer.GenerateStreamerVerificationCode", "Unable to generate a verification code.")
    End If

    guidText = Right$("00000000" & Hex$(guid.Data1), 8) & _
               Right$("0000" & Hex$(guid.Data2), 4) & _
               Right$("0000" & Hex$(guid.Data3), 4)
    For byteIndex = 0 To 7
        guidText = guidText & Right$("0" & Hex$(guid.Data4(byteIndex)), 2)
    Next byteIndex

    GenerateStreamerVerificationCode = "AO-" & Left$(guidText, 12)
    Exit Function

GenerateStreamerVerificationCode_Err:
    Dim errorNumber As Long
    Dim errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    Call TraceError(errorNumber, errorDescription, "ModStreamer.GenerateStreamerVerificationCode", Erl)
    Call Err.Raise(errorNumber, "ModStreamer.GenerateStreamerVerificationCode", errorDescription)
End Function

