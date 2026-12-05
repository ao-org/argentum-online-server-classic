Attribute VB_Name = "modScenarioPotions"
Option Explicit

'Pociones que se sacan al entrar a un escenario y se devuelven al salir.
'Diccionario por escenario: clave "UserId:Slot" -> Array(ObjIndex, Amount). Clave "UserId" marca que ya se guardaron.

Public Function IsEventPotion(ByVal ObjIndex As Integer) As Boolean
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
    Call TraceError(Err.Number, Err.Description, "modScenarioPotions.IsEventPotion", Erl)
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
    Call TraceError(Err.Number, Err.Description, "modScenarioPotions.FindEmptyInventorySlot", Erl)
End Function

Public Sub StorePlayerPotions(ByVal StoredPotions As Dictionary, ByVal UserIndex As Integer)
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
    Call TraceError(Err.Number, Err.Description, "modScenarioPotions.StorePlayerPotions", Erl)
End Sub

Public Sub RestorePlayerPotions(ByVal StoredPotions As Dictionary, ByVal UserIndex As Integer)
    On Error GoTo RestorePlayerPotions_Err
    Dim Slot       As Integer
    Dim TargetSlot As Integer
    Dim StoredKey  As String
    Dim StoredItem As Variant
    With UserList(UserIndex)
        If Not StoredPotions.Exists(CStr(.Id)) Then
            Exit Sub
        End If
        'Primero se borran las pociones obtenidas durante el evento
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
                    Call LogInfoServidor("Escenario: sin lugar para devolver a " & .Name & " el obj " & StoredItem(0) & " x" & StoredItem(1))
                End If
                Call StoredPotions.Remove(StoredKey)
            End If
        Next Slot
        Call StoredPotions.Remove(CStr(.Id))
        Call UpdateUserInv(True, UserIndex, 0)
    End With
    Exit Sub
RestorePlayerPotions_Err:
    Call TraceError(Err.Number, Err.Description, "modScenarioPotions.RestorePlayerPotions", Erl)
End Sub
