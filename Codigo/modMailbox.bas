Attribute VB_Name = "modMailbox"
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
' Buzón: envío de un ítem a cualquier personaje, online u offline.
' Todo correo se guarda en la tabla buzon; si el destinatario está online solo se le avisa.
Option Explicit

Public Enum e_MailboxAction
    MailboxActionSend = 1
    MailboxActionWithdraw = 2
End Enum

Public Type t_MailboxEntry
    mailId        As Long
    ObjIndex      As Integer
    Amount        As Long
    ElementalTags As Long
    senderName    As String
    messageText   As String
    DateCreated   As String
End Type

Public Sub OpenMailbox(ByVal UserIndex As Integer, ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer)
    On Error GoTo OpenMailbox_Err
    Dim mailboxPos As t_WorldPos
    If Not IsMailboxActionReady(UserList(UserIndex).Counters.LastMailboxOpen) Then Exit Sub
    If Not IsMailboxEnabled() Then
        Call WriteLocaleMsg(UserIndex, MSG_CORREO_TEMPORALMENTE_DESHABILITADO, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_EJECUCION)
        Exit Sub
    End If
    If IsStaffUser(UserIndex) Then
        Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_STAFF_NOT_ALLOWED, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
        Exit Sub
    End If
    With UserList(UserIndex)
        If .flags.Muerto = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_MUERTO, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            Exit Sub
        End If
        If .flags.Comerciando Then
            Call WriteLocaleMsg(UserIndex, MSG_COMERCIANDO, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA)
            Exit Sub
        End If
        mailboxPos.Map = Map
        mailboxPos.x = x
        mailboxPos.y = y
        If Distancia(mailboxPos, .pos) > BUZON_MAX_DISTANCE Then
            Call WriteLocaleMsg(UserIndex, MSG_SACERDOTE_PUEDE_CURARTE_DEBIDO_DEMASIADO_LEJOS, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        .flags.OpenMailboxPos = mailboxPos
        Call WriteMailboxOpen(UserIndex, CountPendingMail(.Id), CLng(SvrConfig.GetValue("BuzonSendCost")))
    End With
    Exit Sub
OpenMailbox_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.OpenMailbox", Erl)
End Sub

Public Sub MailboxRequestInbox(ByVal UserIndex As Integer)
    On Error GoTo MailboxRequestInbox_Err
    If Not IsMailboxActionReady(UserList(UserIndex).Counters.LastMailboxQuery) Then Exit Sub
    If Not CanUseOpenMailbox(UserIndex) Then Exit Sub
    Call SendMailboxInbox(UserIndex)
    Exit Sub
MailboxRequestInbox_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.MailboxRequestInbox", Erl)
End Sub

Private Function IsMailboxActionReady(ByRef lastActionTick As Long) As Boolean
    On Error GoTo IsMailboxActionReady_Err
    Dim nowTick As Long
    nowTick = GetTickCountRaw()
    If TicksElapsed(lastActionTick, nowTick) < BUZON_ACTION_COOLDOWN_MS Then Exit Function
    lastActionTick = nowTick
    IsMailboxActionReady = True
    Exit Function
IsMailboxActionReady_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.IsMailboxActionReady", Erl)
End Function

Public Sub MailboxSend(ByVal UserIndex As Integer, ByVal recipientName As String, ByVal Slot As Integer, ByVal Amount As Integer, ByVal messageText As String)
    On Error GoTo MailboxSend_Err
    Dim recipientId       As Long
    Dim recipientRealName As String
    Dim recipientRef      As t_UserReference
    Dim pendingCount      As Integer
    Dim sendCost          As Long
    Dim nowTick           As Long
    Dim sentObj           As t_Obj
    If Not CanUseOpenMailbox(UserIndex) Then Exit Sub
    With UserList(UserIndex)
        nowTick = GetTickCountRaw()
        If TicksElapsed(.Counters.LastMailboxSend, nowTick) < CLng(SvrConfig.GetValue("BuzonSendCooldownMs")) Then
            Call WriteLocaleMsg(UserIndex, MSG_ESPERA_UN_MOMENTO, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        .Counters.LastMailboxSend = nowTick
        recipientName = Trim$(recipientName)
        If LenB(recipientName) = 0 Or Len(recipientName) > BUZON_SENDER_NAME_MAX_LENGTH Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_INVALID_RECIPIENT, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        If Slot < 1 Or Slot > .CurrentInventorySlots Then Exit Sub
        If .invent.Object(Slot).ObjIndex <= 0 Then Exit Sub
        If Amount < 1 Or Amount > .invent.Object(Slot).Amount Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ESA_CANTIDAD_1139, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        If .invent.Object(Slot).Equipped = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_ITEM_EQUIPPED, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        If Not IsItemMailable(.invent.Object(Slot).ObjIndex) Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_ITEM_NOT_ALLOWED, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        sendCost = CLng(SvrConfig.GetValue("BuzonSendCost"))
        If .Stats.GLD < sendCost Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_NOT_ENOUGH_GOLD, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, PonerPuntos(sendCost))
            Exit Sub
        End If
        If Not FindMailRecipient(recipientName, recipientId, recipientRealName) Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_INVALID_RECIPIENT, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        If recipientId = .Id Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_SELF_SEND, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        If IsStaffName(recipientRealName) Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_INVALID_RECIPIENT, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        pendingCount = CountPendingMail(recipientId)
        If pendingCount >= CInt(SvrConfig.GetValue("BuzonMaxPending")) Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_RECIPIENT_FULL, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, recipientRealName)
            Exit Sub
        End If
        messageText = SanitizeMailMessage(messageText)
        sentObj.ObjIndex = .invent.Object(Slot).ObjIndex
        sentObj.Amount = Amount
        sentObj.ElementalTags = .invent.Object(Slot).ElementalTags
        If Not InsertMailboxEntry(recipientId, .Id, .Name, sentObj, messageText) Then
            Call WriteLocaleMsg(UserIndex, MSG_ERROR_AL_REALIZAR_LA_OPERACION, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Call LogMailbox("Fallo el INSERT del envio de " & .Name & " a " & recipientRealName & " (obj " & sentObj.ObjIndex & " x" & sentObj.Amount & ")")
            Exit Sub
        End If
        Call QuitarUserInvItem(UserIndex, Slot, Amount)
        Call UpdateUserInv(False, UserIndex, Slot)
        .Stats.GLD = .Stats.GLD - sendCost
        Call WriteUpdateGold(UserIndex)
        Call SaveChangesInUser(UserIndex)
        Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_SENT, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_INFO, _
                ObjData(sentObj.ObjIndex).Name & Chr$(172) & sentObj.Amount & Chr$(172) & recipientRealName)
        Call LogMailbox(.Name & " envio " & ObjData(sentObj.ObjIndex).Name & " (obj " & sentObj.ObjIndex & ") x" & sentObj.Amount & " a " & recipientRealName & ". Costo: " & sendCost)
        Call WriteMailboxResult(UserIndex, e_MailboxAction.MailboxActionSend, True)
        recipientRef = NameIndex(recipientRealName)
        If IsValidUserRef(recipientRef) Then
            Call WriteLocaleMsg(recipientRef.ArrayIndex, MSG_MAILBOX_NEW_MAIL, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_INFO, .Name)
            Call WriteMailboxNotify(recipientRef.ArrayIndex, pendingCount + 1)
        End If
    End With
    Exit Sub
MailboxSend_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.MailboxSend", Erl)
End Sub

Public Sub MailboxWithdraw(ByVal UserIndex As Integer, ByVal mailId As Long)
    On Error GoTo MailboxWithdraw_Err
    Dim RS          As ADODB.Recordset
    Dim receivedObj As t_Obj
    Dim senderName  As String
    Dim deliverySlot As Integer
    If Not IsMailboxActionReady(UserList(UserIndex).Counters.LastMailboxQuery) Then Exit Sub
    If Not CanUseOpenMailbox(UserIndex) Then Exit Sub
    With UserList(UserIndex)
        Set RS = Query("SELECT item_id, amount, elemental_tags, sender_name FROM buzon WHERE id = ? AND recipient_id = ?;", mailId, .Id)
        If RS Is Nothing Then
            Call WriteLocaleMsg(UserIndex, MSG_ERROR_AL_REALIZAR_LA_OPERACION, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Sub
        End If
        If RS.EOF Then
            Call RS.Close
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_NOT_FOUND, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Call SendMailboxInbox(UserIndex)
            Exit Sub
        End If
        receivedObj.ObjIndex = CInt(RS!item_id)
        receivedObj.Amount = CLng(RS!Amount)
        receivedObj.ElementalTags = CLng(RS!elemental_tags)
        senderName = CStr(RS!sender_name)
        Call RS.Close
        If receivedObj.ObjIndex < 1 Or receivedObj.ObjIndex > NumObjDatas Then
            Call WriteLocaleMsg(UserIndex, MSG_ERROR_AL_REALIZAR_LA_OPERACION, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Call LogMailbox("Correo " & mailId & " de " & .Name & " tiene un objeto invalido (" & receivedObj.ObjIndex & ")")
            Exit Sub
        End If
        deliverySlot = FindMailboxDeliverySlot(UserIndex, receivedObj)
        If deliverySlot = 0 Then
            Call WriteLocaleMsg(UserIndex, MsgInventoryIsFull, e_TextChannel.TEXTCHANNEL_COMBAT, e_FontTypeNames.FONTTYPE_FIGHT)
            Exit Sub
        End If
        If Not ClaimMailboxEntry(mailId, .Id) Then
            Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_NOT_FOUND, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
            Call SendMailboxInbox(UserIndex)
            Exit Sub
        End If
        Call PutItemInInventorySlot(UserIndex, deliverySlot, receivedObj)
        Call SaveChangesInUser(UserIndex)
        Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_WITHDRAWN, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_INFO, _
                ObjData(receivedObj.ObjIndex).Name & Chr$(172) & receivedObj.Amount)
        Call LogMailbox(.Name & " retiro " & ObjData(receivedObj.ObjIndex).Name & " (obj " & receivedObj.ObjIndex & ") x" & receivedObj.Amount & " enviado por " & senderName & " (correo " & mailId & ")")
    End With
    Call WriteMailboxResult(UserIndex, e_MailboxAction.MailboxActionWithdraw, True)
    Call SendMailboxInbox(UserIndex)
    Exit Sub
MailboxWithdraw_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.MailboxWithdraw", Erl)
End Sub

Private Function GetLastChangesCount() As Long
    On Error GoTo GetLastChangesCount_Err
    Dim changesRS As ADODB.Recordset
    GetLastChangesCount = -1
    Set changesRS = Query("SELECT changes();")
    If changesRS Is Nothing Then Exit Function
    If Not changesRS.EOF Then
        GetLastChangesCount = CLng(changesRS.Fields(0).value)
    End If
    Call changesRS.Close
    Exit Function
GetLastChangesCount_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.GetLastChangesCount", Erl)
End Function

Private Function ClaimMailboxEntry(ByVal mailId As Long, ByVal recipientId As Long) As Boolean
    On Error GoTo ClaimMailboxEntry_Err
    Dim deleteResult As ADODB.Recordset
    Set deleteResult = Query("DELETE FROM buzon WHERE id = ? AND recipient_id = ?;", mailId, recipientId)
    If deleteResult Is Nothing Then
        Call LogMailbox("Fallo el DELETE del correo " & mailId & " (destinatario " & recipientId & ")")
        Exit Function
    End If
    ClaimMailboxEntry = (GetLastChangesCount() = 1)
    Exit Function
ClaimMailboxEntry_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.ClaimMailboxEntry", Erl)
End Function

Private Function InsertMailboxEntry(ByVal recipientId As Long, ByVal senderId As Long, ByVal senderName As String, ByRef sentObj As t_Obj, ByVal messageText As String) As Boolean
    On Error GoTo InsertMailboxEntry_Err
    Dim insertResult As ADODB.Recordset
    Set insertResult = Query("INSERT INTO buzon (recipient_id, sender_id, sender_name, item_id, amount, elemental_tags, message) VALUES (?, ?, ?, ?, ?, ?, ?);", _
            recipientId, senderId, senderName, sentObj.ObjIndex, sentObj.Amount, sentObj.ElementalTags, messageText)
    If insertResult Is Nothing Then Exit Function
    InsertMailboxEntry = (GetLastChangesCount() = 1)
    Exit Function
InsertMailboxEntry_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.InsertMailboxEntry", Erl)
End Function

Public Sub NotifyPendingMailOnLogin(ByVal UserIndex As Integer)
    On Error GoTo NotifyPendingMailOnLogin_Err
    Dim pendingCount As Integer
    If Not IsMailboxEnabled() Then Exit Sub
    If IsStaffUser(UserIndex) Then Exit Sub
    pendingCount = CountPendingMail(UserList(UserIndex).Id)
    If pendingCount = 0 Then Exit Sub
    Call WriteLocaleMsg(UserIndex, MSG_MAILBOX_PENDING_ON_LOGIN, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_INFO, CStr(pendingCount))
    Call WriteMailboxNotify(UserIndex, pendingCount)
    Exit Sub
NotifyPendingMailOnLogin_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.NotifyPendingMailOnLogin", Erl)
End Sub

Public Function CountPendingMail(ByVal recipientId As Long) As Integer
    On Error GoTo CountPendingMail_Err
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT COUNT(*) AS total FROM buzon WHERE recipient_id = ?;", recipientId)
    If RS Is Nothing Then Exit Function
    If Not RS.EOF Then CountPendingMail = CInt(RS!total)
    Call RS.Close
    Exit Function
CountPendingMail_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.CountPendingMail", Erl)
End Function

Private Sub SendMailboxInbox(ByVal UserIndex As Integer)
    On Error GoTo SendMailboxInbox_Err
    Dim RS         As ADODB.Recordset
    Dim entries()  As t_MailboxEntry
    Dim entryCount As Integer
    Dim maxPending As Integer
    maxPending = CInt(SvrConfig.GetValue("BuzonMaxPending"))
    If maxPending < 1 Then Exit Sub
    ReDim entries(1 To maxPending) As t_MailboxEntry
    Set RS = Query("SELECT id, item_id, amount, elemental_tags, sender_name, message, date_created FROM buzon WHERE recipient_id = ? ORDER BY id LIMIT ?;", _
            UserList(UserIndex).Id, maxPending)
    If Not RS Is Nothing Then
        Do While Not RS.EOF And entryCount < maxPending
            entryCount = entryCount + 1
            With entries(entryCount)
                .mailId = CLng(RS!Id)
                .ObjIndex = CInt(RS!item_id)
                .Amount = CLng(RS!Amount)
                .ElementalTags = CLng(RS!elemental_tags)
                .senderName = CStr(RS!sender_name)
                .messageText = CStr(RS!message)
                .DateCreated = CStr(RS!date_created)
            End With
            Call RS.MoveNext
        Loop
        Call RS.Close
    End If
    Call WriteMailboxInbox(UserIndex, entries, entryCount)
    Call WriteMailboxNotify(UserIndex, entryCount)
    Exit Sub
SendMailboxInbox_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.SendMailboxInbox", Erl)
End Sub

Private Function CanUseOpenMailbox(ByVal UserIndex As Integer) As Boolean
    On Error GoTo CanUseOpenMailbox_Err
    If Not IsMailboxEnabled() Then
        Call WriteLocaleMsg(UserIndex, MSG_CORREO_TEMPORALMENTE_DESHABILITADO, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_EJECUCION)
        Exit Function
    End If
    If IsStaffUser(UserIndex) Then Exit Function
    With UserList(UserIndex)
        If .flags.Muerto = 1 Then Exit Function
        If .flags.Comerciando Then Exit Function
        If .flags.OpenMailboxPos.Map = 0 Then Exit Function
        If .flags.OpenMailboxPos.Map <> .pos.Map Then Exit Function
        If Distancia(.flags.OpenMailboxPos, .pos) > BUZON_MAX_DISTANCE Then
            Call WriteLocaleMsg(UserIndex, MSG_SACERDOTE_PUEDE_CURARTE_DEBIDO_DEMASIADO_LEJOS, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Exit Function
        End If
    End With
    CanUseOpenMailbox = True
    Exit Function
CanUseOpenMailbox_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.CanUseOpenMailbox", Erl)
End Function

Private Function FindMailRecipient(ByVal recipientName As String, ByRef recipientId As Long, ByRef recipientRealName As String) As Boolean
    On Error GoTo FindMailRecipient_Err
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT id, name FROM user WHERE name = ? COLLATE NOCASE AND deleted = 0;", recipientName)
    If RS Is Nothing Then Exit Function
    If Not RS.EOF Then
        recipientId = CLng(RS!Id)
        recipientRealName = CStr(RS!Name)
        FindMailRecipient = True
    End If
    Call RS.Close
    Exit Function
FindMailRecipient_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.FindMailRecipient", Erl)
End Function

Private Function IsMailboxEnabled() As Boolean
    IsMailboxEnabled = (CInt(SvrConfig.GetValue("BuzonEnabled")) = 1)
End Function

Private Function IsItemMailable(ByVal ObjIndex As Integer) As Boolean
    If ObjIndex < 1 Or ObjIndex > NumObjDatas Then Exit Function
    If ObjData(ObjIndex).Instransferible = 1 Then Exit Function
    If ObjData(ObjIndex).Newbie = 1 Then Exit Function
    IsItemMailable = True
End Function

Private Function GetStaffPrivilegesMask() As Long
    GetStaffPrivilegesMask = e_PlayerType.RoleMaster Or e_PlayerType.Consejero Or e_PlayerType.SemiDios Or e_PlayerType.Dios Or e_PlayerType.Admin
End Function

Private Function IsStaffUser(ByVal UserIndex As Integer) As Boolean
    IsStaffUser = (UserList(UserIndex).flags.Privilegios And GetStaffPrivilegesMask()) <> 0
End Function

Private Function IsStaffName(ByVal characterName As String) As Boolean
    IsStaffName = EsAdmin(characterName) Or EsDios(characterName) Or EsSemiDios(characterName) Or EsConsejero(characterName) Or EsRolesMaster(characterName)
End Function

Private Function SanitizeMailMessage(ByVal rawText As String) As String
    Dim charIndex As Long
    Dim charCode  As Long
    Dim cleanText As String
    rawText = Left$(rawText, BUZON_MESSAGE_MAX_LENGTH)
    For charIndex = 1 To Len(rawText)
        charCode = AscW(mid$(rawText, charIndex, 1))
        If charCode >= 32 And charCode <> 172 Then cleanText = cleanText & mid$(rawText, charIndex, 1)
    Next charIndex
    SanitizeMailMessage = Trim$(cleanText)
End Function

Private Function FindMailboxDeliverySlot(ByVal UserIndex As Integer, ByRef deliveredObj As t_Obj) As Integer
    On Error GoTo FindMailboxDeliverySlot_Err
    Dim slotIndex      As Integer
    Dim lastSlot       As Integer
    Dim firstEmptySlot As Integer
    lastSlot = MAX_USERINVENTORY_SLOTS
    If UserList(UserIndex).CurrentInventorySlots < lastSlot Then lastSlot = UserList(UserIndex).CurrentInventorySlots
    For slotIndex = 1 To lastSlot
        With UserList(UserIndex).invent.Object(slotIndex)
            If .ObjIndex = deliveredObj.ObjIndex And .ElementalTags = deliveredObj.ElementalTags And .Amount + deliveredObj.Amount <= GetMaxInvOBJ() Then
                FindMailboxDeliverySlot = slotIndex
                Exit Function
            End If
            If .ObjIndex = 0 And firstEmptySlot = 0 Then firstEmptySlot = slotIndex
        End With
    Next slotIndex
    FindMailboxDeliverySlot = firstEmptySlot
    Exit Function
FindMailboxDeliverySlot_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.FindMailboxDeliverySlot", Erl)
End Function

Private Sub PutItemInInventorySlot(ByVal UserIndex As Integer, ByVal Slot As Integer, ByRef deliveredObj As t_Obj)
    On Error GoTo PutItemInInventorySlot_Err
    With UserList(UserIndex).invent
        If .Object(Slot).ObjIndex = 0 Then .NroItems = .NroItems + 1
        .Object(Slot).ObjIndex = deliveredObj.ObjIndex
        .Object(Slot).Amount = .Object(Slot).Amount + deliveredObj.Amount
        .Object(Slot).ElementalTags = deliveredObj.ElementalTags
    End With
    Call UpdateUserInv(False, UserIndex, Slot)
    UserList(UserIndex).flags.ModificoInventario = True
    Exit Sub
PutItemInInventorySlot_Err:
    Call TraceError(Err.Number, Err.Description, "modMailbox.PutItemInInventorySlot", Erl)
End Sub
