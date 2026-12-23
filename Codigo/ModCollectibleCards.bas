Attribute VB_Name = "ModCollectibleCards"
Option Explicit

'Cards And Npcs should be saved as the following
'If i have a scorpion npc and his card is the objIndex 32
'both the scorpion npc and the objindex32 should have matching properties
'CollectibleCardIndex (1-1024)
'CollectibleCardIndex is the direct index into the AccountCollectibleCardQuantities array
'If the card visually says that the scorpion is #234, then the quantity is stored at
'AccountCollectibleCardQuantities(234)
'Then the game compares the npc value with the value that the player has in his account
'whenever the business logic sees fit (eg: combat, finance, etc)

Private Const MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE As Integer = MAXCOLLECTIBLECARDS
Private Const MAX_CARD_QUANTITY_PER_CARD          As Integer = 10
Private Const MAX_CARD_BONUS_LEVELS               As Integer = 4
Private Const EXP_BONUS_LEVELS                    As Integer = 4
Private Const DAMAGE_BONUS_LEVELS                 As Integer = 3
Private Const DAMAGE_REDUCTION_LEVELS             As Integer = 3
Private Const DROP_BONUS_LEVELS                   As Integer = 2
Private Const CARD_RARITY_COUNT                   As Integer = 3
Private Const NO_CARD_BONUS                       As Single = 1

Private Type t_CardBonusTable
    BaseValue  As Single
    LevelCount As Integer
    Thresholds(1 To MAX_CARD_BONUS_LEVELS) As Long
    Values(1 To MAX_CARD_BONUS_LEVELS)     As Single
End Type

Private CardSettingsLoaded   As Boolean
Private RarityQuantities(1 To CARD_RARITY_COUNT) As Integer
Private ExpBonusTable        As t_CardBonusTable
Private DamageBonusTable     As t_CardBonusTable
Private DamageReductionTable As t_CardBonusTable
Private DropBonusTable       As t_CardBonusTable

Public Enum e_CardRarity
    Bronce = 1
    Silver = 2
    gold = 3
End Enum

Private Const UPSERT_NEW_COLLECTIBLE_CARDS As String = _
    "INSERT INTO account_collectible_cards (account_id, card_quantities) " & _
    "VALUES (?, ?) " & _
    "ON CONFLICT(account_id) " & _
    "DO UPDATE SET card_quantities = excluded.card_quantities;"
    
Private Const GET_ACCOUNT_COLLECTIBLE_CARDS As String = "SELECT card_quantities FROM account_collectible_cards WHERE account_id = ?"

Public Sub ResetUserAccountCollectibleCardCollection(ByRef User As t_User)
    ' Clears the in-memory card collection held by a user slot.
    '
    ' WHY THIS EXISTS: user slots are reused across sessions. When a player
    ' disconnects, ResetUserSlot wipes most fields but NOT the card arrays, so
    ' the freed slot keeps the previous account's card data in memory. If the
    ' next account to occupy the slot has no saved blob in the
    ' account_collectible_cards table (the SELECT hits EOF), that stale data
    ' would be left untouched and the new account would inherit the previous
    ' account's card collection and all its gameplay bonuses (EXP, damage,
    ' damage reduction and drop rate).
    '
    ' This routine is called both when a slot is freed (TCP.ResetUserSlot) and
    ' right before loading a collection from the database, so the arrays are
    ' always consistent with the account that is currently logged in.
    On Error GoTo ResetUserAccountCollectibleCardCollection_Err
    Dim i As Integer

    For i = 1 To MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE
        User.AccountCollectibleCardQuantities(i) = 0
    Next i
    User.flags.CollectibleCardCollectionLoaded = False
    Exit Sub

ResetUserAccountCollectibleCardCollection_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.ResetUserAccountCollectibleCardCollection", Erl)
End Sub

Private Function ReadAccountCollectibleCards(ByVal accountId As Long, ByRef QuantityData() As Byte, ByRef HasSavedData As Boolean) As Boolean
    On Error GoTo ReadAccountCollectibleCards_Err
    Dim RS  As ADODB.Recordset
    Dim Cmd As ADODB.Command

    HasSavedData = False

    Set Cmd = New ADODB.Command
    With Cmd
        .ActiveConnection = Connection
        .CommandText = GET_ACCOUNT_COLLECTIBLE_CARDS
        .CommandType = adCmdText
        .parameters.Append .CreateParameter("@AccountID", adInteger, adParamInput, , accountId)
        Set RS = .Execute
    End With

    If RS Is Nothing Then
        Set cmd = Nothing
        Exit Function
    End If

    If Not RS.EOF Then
        If Not IsNull(RS!card_quantities) Then
            QuantityData = RS!card_quantities
            HasSavedData = True
        End If
    End If
    Call RS.Close

    Set RS = Nothing
    Set Cmd = Nothing
    ReadAccountCollectibleCards = True
    Exit Function

ReadAccountCollectibleCards_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.ReadAccountCollectibleCards", Erl)
    If Not RS Is Nothing Then
        If RS.State = adStateOpen Then Call RS.Close
    End If
    Set RS = Nothing
    Set Cmd = Nothing
End Function

Private Function GetStoredCardQuantity(ByRef QuantityData() As Byte, ByVal CardIndex As Integer) As Byte
    On Error GoTo GetStoredCardQuantity_Err

    ' The stored blob is 0-based and may be shorter than the full collection
    If CardIndex - 1 > UBound(QuantityData) Then Exit Function
    GetStoredCardQuantity = QuantityData(CardIndex - 1)
    Exit Function

GetStoredCardQuantity_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetStoredCardQuantity", Erl)
End Function

Public Sub SetupUserAccountAccountCollectibleCardBitArray(ByRef User As t_User)
    On Error GoTo GetUserCollectibleCards_Err
    Dim QuantityData() As Byte
    Dim HasSavedData   As Boolean
    Dim i              As Integer

    ' Wipe any card data left in memory by a previous account that occupied
    ' this slot before loading the real collection for the current account.
    ' Without this, an account with no saved blob (EOF on the SELECT below)
    ' would silently keep the previous account's cards.
    Call ResetUserAccountCollectibleCardCollection(User)

    ' If the read fails the collection stays marked as not loaded, so the
    ' player cannot consume cards and nothing overwrites the stored progress.
    If Not ReadAccountCollectibleCards(User.accountId, QuantityData, HasSavedData) Then Exit Sub

    If HasSavedData Then
        For i = 1 To MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE
            User.AccountCollectibleCardQuantities(i) = GetStoredCardQuantity(QuantityData, i)
        Next i
    End If

    User.flags.CollectibleCardCollectionLoaded = True
    Exit Sub

GetUserCollectibleCards_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.SetupUserAccountAccountCollectibleCardBitArray", Erl)
End Sub

Public Function SaveUserAccountCollectibleCards(ByVal UserIndex As Integer) As Boolean
    On Error GoTo SaveUserAccountCollectibleCards_Err
    Dim cmd            As ADODB.Command
    Dim QuantityData(0 To MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE - 1) As Byte
    Dim StoredData()   As Byte
    Dim HasSavedData   As Boolean
    Dim storedQuantity As Byte
    Dim i              As Integer

    ' Card quantities only grow. Merge with what is already stored and keep the
    ' highest value per card, so a stale or empty in-memory collection can never
    ' lower progress saved in the database. If the read fails, nothing is written.
    If Not ReadAccountCollectibleCards(UserList(UserIndex).accountId, StoredData, HasSavedData) Then Exit Function

    With UserList(UserIndex)
        For i = 1 To MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE
            If HasSavedData Then
                storedQuantity = GetStoredCardQuantity(StoredData, i)
                If storedQuantity > .AccountCollectibleCardQuantities(i) Then
                    Call LogCardCollectionRestored(.accountId, i, .AccountCollectibleCardQuantities(i), storedQuantity)
                    .AccountCollectibleCardQuantities(i) = storedQuantity
                End If
            End If
            QuantityData(i - 1) = .AccountCollectibleCardQuantities(i)
        Next i
    End With

    ' Create command to upsert the blob
    Set Cmd = New ADODB.Command
    With Cmd
        .ActiveConnection = Connection
        .CommandText = UPSERT_NEW_COLLECTIBLE_CARDS
        .CommandType = adCmdText
        .Parameters.Append .CreateParameter("@AccountID", adInteger, adParamInput, , UserList(UserIndex).AccountID)
        .Parameters.Append .CreateParameter("@QuantityData", adVarBinary, adParamInput, MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE, QuantityData)
        Call .Execute
    End With

    Set Cmd = Nothing
    SaveUserAccountCollectibleCards = True
    Exit Function

SaveUserAccountCollectibleCards_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.SaveUserAccountCollectibleCards", Erl)
    Set Cmd = Nothing
End Function

Public Function AddCollectibleCardToUser(ByVal UserIndex As Integer, ByRef ObjCard As t_Obj) As Boolean
    On Error GoTo AddCollectibleCardToUser_Err
    Dim CardIndex     As Integer
    Dim QuantityToAdd As Integer
    Dim NewQuantity   As Integer

    If ObjCard.ObjIndex = 0 Then Exit Function
    If Not UserList(UserIndex).flags.CollectibleCardCollectionLoaded Then Exit Function

    CardIndex = ObjData(ObjCard.ObjIndex).CollectibleCardIndex
    If CardIndex < 1 Or CardIndex > MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE Then Exit Function

    ' A card with an invalid rarity adds nothing, so it must not be consumed
    QuantityToAdd = GetCardRarityQuantity(ObjData(ObjCard.ObjIndex).CollectibleCardRarity)
    If QuantityToAdd <= 0 Then Exit Function

    With UserList(UserIndex)
        If .AccountCollectibleCardQuantities(CardIndex) >= MAX_CARD_QUANTITY_PER_CARD Then Exit Function

        NewQuantity = .AccountCollectibleCardQuantities(CardIndex) + QuantityToAdd
        If NewQuantity > MAX_CARD_QUANTITY_PER_CARD Then
            NewQuantity = MAX_CARD_QUANTITY_PER_CARD
            'Msg2372=Alcanzaste el máximo de 10 en esta carta. El excedente se perdió.
            Call WriteLocaleMsg(UserIndex, MSG_CARD_MAX_REACHED_EXCESS_LOST, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
        End If

        .AccountCollectibleCardQuantities(CardIndex) = CByte(NewQuantity)
        .flags.DirtyCollectibleCardCollection = True
    End With

    AddCollectibleCardToUser = True
    Exit Function

AddCollectibleCardToUser_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.AddCollectibleCardToUser", Erl)
End Function

Private Function GetCardRarityQuantity(ByVal CardRarity As Integer) As Integer
    On Error GoTo GetCardRarityQuantity_Err

    If Not CardSettingsLoaded Then Exit Function
    If CardRarity < 1 Or CardRarity > CARD_RARITY_COUNT Then Exit Function
    GetCardRarityQuantity = RarityQuantities(CardRarity)
    Exit Function

GetCardRarityQuantity_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetCardRarityQuantity", Erl)
End Function

Public Sub LoadCollectibleCardSettings()
    On Error GoTo LoadCollectibleCardSettings_Err

    CardSettingsLoaded = False

    RarityQuantities(e_CardRarity.Bronce) = CInt(SvrConfig.GetValue("CardBronceQuantity"))
    RarityQuantities(e_CardRarity.Silver) = CInt(SvrConfig.GetValue("CardSilverQuantity"))
    RarityQuantities(e_CardRarity.gold) = CInt(SvrConfig.GetValue("CardGoldQuantity"))

    Call LoadCardBonusTable(ExpBonusTable, "CardExpBonus", EXP_BONUS_LEVELS)
    Call LoadCardBonusTable(DamageBonusTable, "CardDamageBonus", DAMAGE_BONUS_LEVELS)
    Call LoadCardBonusTable(DamageReductionTable, "CardDamageReduction", DAMAGE_REDUCTION_LEVELS)
    Call LoadCardBonusTable(DropBonusTable, "CardDropBonus", DROP_BONUS_LEVELS)

    CardSettingsLoaded = True
    Exit Sub

LoadCollectibleCardSettings_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.LoadCollectibleCardSettings", Erl)
End Sub

Private Sub LoadCardBonusTable(ByRef Table As t_CardBonusTable, ByVal KeyPrefix As String, ByVal LevelCount As Integer)
    On Error GoTo LoadCardBonusTable_Err
    Dim Level As Integer

    ' Keys follow the pattern <Prefix>Base, <Prefix>Lvl<N> and <Prefix><N>
    Table.BaseValue = CSng(SvrConfig.GetValue(KeyPrefix & "Base"))
    Table.LevelCount = LevelCount
    For Level = 1 To LevelCount
        Table.Thresholds(Level) = CLng(SvrConfig.GetValue(KeyPrefix & "Lvl" & Level))
        Table.Values(Level) = CSng(SvrConfig.GetValue(KeyPrefix & Level))
    Next Level
    Exit Sub

LoadCardBonusTable_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.LoadCardBonusTable", Erl)
End Sub

Private Function GetCardBonusValue(ByRef Table As t_CardBonusTable, ByVal CardQuantity As Byte) As Single
    On Error GoTo GetCardBonusValue_Err
    Dim Level As Integer

    GetCardBonusValue = NO_CARD_BONUS
    If Not CardSettingsLoaded Then Exit Function

    ' Same rule as before: the highest level reached wins
    GetCardBonusValue = Table.BaseValue
    For Level = 1 To Table.LevelCount
        If CardQuantity >= Table.Thresholds(Level) Then GetCardBonusValue = Table.Values(Level)
    Next Level
    Exit Function

GetCardBonusValue_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetCardBonusValue", Erl)
    GetCardBonusValue = NO_CARD_BONUS
End Function

Private Function GetCardBonusForCardIndex(ByVal UserIndex As Integer, ByVal CardIndex As Integer, ByRef Table As t_CardBonusTable) As Single
    On Error GoTo GetCardBonusForCardIndex_Err

    GetCardBonusForCardIndex = NO_CARD_BONUS
    If CardIndex < 1 Or CardIndex > MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE Then Exit Function
    GetCardBonusForCardIndex = GetCardBonusValue(Table, UserList(UserIndex).AccountCollectibleCardQuantities(CardIndex))
    Exit Function

GetCardBonusForCardIndex_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetCardBonusForCardIndex", Erl)
    GetCardBonusForCardIndex = NO_CARD_BONUS
End Function

Public Function GetUserCardQuantity(ByVal UserIndex As Integer, ByVal CardIndex As Integer) As Byte
    On Error GoTo GetUserCardQuantity_Err
    ' Returns the quantity of a specific card (0-255)
    If CardIndex < 1 Or CardIndex > MAX_COLLECTIBLE_CARDS_QUANTITY_SIZE Then
        GetUserCardQuantity = 0
    Else
        GetUserCardQuantity = UserList(UserIndex).AccountCollectibleCardQuantities(CardIndex)
    End If
    Exit Function

GetUserCardQuantity_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetUserCardQuantity", Erl)
End Function

Public Function GetCardExpBonusForNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Single
    ' Returns the EXP multiplier for this NPC's card (1.0 = no bonus)
    On Error GoTo GetCardExpBonusForNpc_Err
    GetCardExpBonusForNpc = GetCardBonusForCardIndex(UserIndex, NpcList(NpcIndex).CollectibleCardIndex, ExpBonusTable)
    Exit Function

GetCardExpBonusForNpc_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetCardExpBonusForNpc", Erl)
    GetCardExpBonusForNpc = NO_CARD_BONUS
End Function

Public Function GetCardDamageBonusForNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Single
    ' Returns the damage multiplier against this NPC (1.0 = no bonus)
    On Error GoTo GetCardDamageBonusForNpc_Err
    GetCardDamageBonusForNpc = GetCardBonusForCardIndex(UserIndex, NpcList(NpcIndex).CollectibleCardIndex, DamageBonusTable)
    Exit Function

GetCardDamageBonusForNpc_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetCardDamageBonusForNpc", Erl)
    GetCardDamageBonusForNpc = NO_CARD_BONUS
End Function

Public Function GetCardDamageReductionForNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Single
    ' Returns the incoming damage multiplier from this NPC (1.0 = full damage, 0.8 = 20% reduction)
    On Error GoTo GetCardDamageReductionForNpc_Err
    GetCardDamageReductionForNpc = GetCardBonusForCardIndex(UserIndex, NpcList(NpcIndex).CollectibleCardIndex, DamageReductionTable)
    Exit Function

GetCardDamageReductionForNpc_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetCardDamageReductionForNpc", Erl)
    GetCardDamageReductionForNpc = NO_CARD_BONUS
End Function

Public Function GetCardDropBonusForNpc(ByVal UserIndex As Integer, ByRef Npc As t_Npc) As Single
    ' Returns the drop multiplier for this NPC (1.0 = no bonus)
    On Error GoTo GetCardDropBonusForNpc_Err
    GetCardDropBonusForNpc = GetCardBonusForCardIndex(UserIndex, Npc.CollectibleCardIndex, DropBonusTable)
    Exit Function

GetCardDropBonusForNpc_Err:
    Call TraceError(Err.Number, Err.Description, "ModCollectibleCards.GetCardDropBonusForNpc", Erl)
    GetCardDropBonusForNpc = NO_CARD_BONUS
End Function
