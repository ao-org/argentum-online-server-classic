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
Private Const NIVEL_MINIMO_ELO          As Byte = 35
Private Const FACTOR_ELO                As Single = 0.1
Private Const RONDAS_MAXIMAS            As Byte = 3
Private Const VICTORIAS_PARA_GANAR      As Integer = 2
Private Const PUNTAJE_ABANDONO          As Integer = 123
Private Const NPC_BANQUERO_RETO         As Integer = 3
Private Const TIEMPO_DEPOSITO_ITEMS     As Integer = 60
Private Const TIEMPO_DEPOSITO_ITEMS_DBG As Integer = 20
Private Const SIN_CUENTA_REGRESIVA      As Integer = -1

Public Retos          As t_Retos
' Clave: índice del oferente. Valor: su nombre, para validar que el slot siga siendo suyo al salir de la cola
Private ListaDeEspera As New Dictionary

Private Const BLOOD_DUEL_SLOT_COUNT        As Byte = 2
Private Const BLOOD_DUEL_WAIT_SECONDS      As Long = 5
Private Const MILLISECONDS_PER_SECOND      As Long = 1000
Private Const BLOOD_DUEL_NO_POTION_LIMIT   As Integer = -1
Private Const TICK_COUNT_MASK              As Long = &H7FFFFFFF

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
End Type

Private BloodDuels()   As t_BloodDuel
Private BloodDuelCount As Integer
Private BloodDuelFee   As Long

Public Sub CargarInfoRetos()
    On Error GoTo CargarInfoRetos_Err
    Dim File As clsIniManager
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
        #If DEBUGGING Then
            .TiempoConteo = 3
        #Else
            .TiempoConteo = val(File.GetValue("Retos", "TiempoConteo"))
        #End If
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
    Set File = Nothing
    Exit Sub
CargarInfoRetos_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CargarInfoRetos", Erl)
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
        If LenB(JugadoresStr) <= 0 Then Exit Sub
        Dim Jugadores() As String: Jugadores = Split(JugadoresStr, ";")
        If UBound(Jugadores) > TamanoReal - 1 Or UBound(Jugadores) Mod 2 = 1 Then Exit Sub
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
        If Not PuedeRetoConMensaje(UserIndex) Then Exit Sub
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
                    If Not PuedeReto(tIndex.ArrayIndex) Then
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

Public Sub AceptarReto(ByVal UserIndex As Integer, OferenteName As String)
    On Error GoTo ErrHandler
    If Not PuedeRetoConMensaje(UserIndex) Then Exit Sub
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

Private Sub BuscarSala(ByVal Oferente As Integer)
    On Error GoTo ErrHandler
    With UserList(Oferente).flags.SolicitudReto
        If Retos.SalasLibres <= 0 Then
            ListaDeEspera.item(Oferente) = UserList(Oferente).name
            .Estado = e_SolicitudRetoEstado.EnCola
            Call MensajeATodosSolicitud(Oferente, MSG_RETO_SIN_SALAS, vbNullString, e_FontTypeNames.FONTTYPE_FIGHT)
            Exit Sub
        End If
        Dim Sala As Integer, SalaAleatoria As Integer
        SalaAleatoria = RandomNumber(1, Retos.SalasLibres)
        For Sala = 1 To Retos.TotalSalas
            If Not Retos.Salas(Sala).EnUso Then
                SalaAleatoria = SalaAleatoria - 1
                If SalaAleatoria = 0 Then Exit For
            End If
        Next
        ' Contador desincronizado: no hay ninguna sala libre de verdad, el reto espera en la cola
        If Sala > Retos.TotalSalas Then
            Call LogError("ModRetos.BuscarSala: SalasLibres desincronizado (" & Retos.SalasLibres & ")")
            ListaDeEspera.item(Oferente) = UserList(Oferente).Name
            .Estado = e_SolicitudRetoEstado.EnCola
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
    With UserList(Oferente).flags.SolicitudReto
        ' Última comprobación de si todos pueden entrar/pagar
        If Not TodosPuedenReto(Oferente) Then Exit Sub
        Dim Apuesta As Long, ApuestaStr As String
        Apuesta = .Apuesta
        ApuestaStr = PonerPuntos(Apuesta)
        ' Calculamos el tamaño del equipo
        Retos.Salas(Sala).TamañoEquipoIzq = UBound(.Jugadores) \ 2 + 1
        Retos.Salas(Sala).TamañoEquipoDer = Retos.Salas(Sala).TamañoEquipoIzq
        ' Reservamos espacio para los jugadores (incluyendo al oferente)
        ReDim Retos.Salas(Sala).Jugadores(0 To UBound(.Jugadores) + 1)
        ' Tiramos una moneda (50-50) y decidimos si agregar al oferente al inicio o al final de la lista
        Dim Moneda As Byte
        Moneda = RandomNumber(0, 1)
        Dim CurIndex As Integer
        If Moneda = 0 Then
            ' Agregamos al oferente al inicio (su equipo juega a la izquierda)
            Call SetUserRef(Retos.Salas(Sala).Jugadores(CurIndex), Oferente)
            CurIndex = CurIndex + 1
        End If
        Dim i As Integer
        ' Agregamos los jugadores alternando 1 y 1 (en los índices pares está el equipo izquierdo y en los impares el derecho - el array empieza en cero)
        For i = 0 To UBound(.Jugadores)
            Retos.Salas(Sala).Jugadores(CurIndex) = .Jugadores(i).CurIndex
            CurIndex = CurIndex + 1
            ' Reset flag
            Call SetUserRef(UserList(.Jugadores(i).CurIndex.ArrayIndex).flags.AceptoReto, 0)
        Next
        If Moneda = 1 Then
            ' Agregamos al oferente al final (su equipo juega a la derecha)
            Call SetUserRef(Retos.Salas(Sala).Jugadores(CurIndex), Oferente)
        End If
        ' Reset estado de la solicitud, ya que no la necesitamos más
        .Estado = e_SolicitudRetoEstado.Libre
    End With
    With Retos.Salas(Sala)
        .EnUso = True
        .Fase = e_FaseReto.EnJuego
        .TiempoItems = 0
        .Puntaje = 0
        .Ronda = 1
        .Apuesta = Apuesta
        .TiempoRestante = Retos.DuracionMaxima
        .CaenItems = UserList(Oferente).flags.SolicitudReto.CaenItems
        .EsDueloSangre = False
        .DueloSangreIndex = 0
        Dim tUser As t_UserReference
        For i = 0 To UBound(.Jugadores)
            tUser = .Jugadores(i)
            ' Le cobramos
            UserList(tUser.ArrayIndex).Stats.GLD = UserList(tUser.ArrayIndex).Stats.GLD - Apuesta
            Call WriteUpdateGold(tUser.ArrayIndex)
            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_OTORGAS_MONEDAS_ORO_POZO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, ApuestaStr) ' Msg1966=Otorgas ¬1 monedas de oro al pozo del reto.
            ' Desmontamos
            If UserList(tUser.ArrayIndex).flags.Montado <> 0 Then
                Call DoMontar(tUser.ArrayIndex, ObjData(UserList(tUser.ArrayIndex).invent.EquippedSaddleObjIndex), UserList(tUser.ArrayIndex).invent.EquippedSaddleSlot, True)
            End If
            ' Dejamos de navegar
            If UserList(tUser.ArrayIndex).flags.Nadando <> 0 Or UserList(tUser.ArrayIndex).flags.Navegando <> 0 Then
                Call DoNavega(tUser.ArrayIndex, ObjData(UserList(tUser.ArrayIndex).invent.EquippedShipObjIndex), UserList(tUser.ArrayIndex).invent.EquippedShipSlot)
            End If
            ' Cancelamos una runa o /HOGAR en curso: no pueden completarse dentro de la arena
            If UserList(tUser.ArrayIndex).Counters.TimerBarra > 0 Then
                Call CancelPendingAction(tUser.ArrayIndex)
            End If
            ' Asignamos flags
            With UserList(tUser.ArrayIndex).flags
                .EnReto = True
                .EquipoReto = IIf(i Mod 2, e_EquipoReto.Derecha, e_EquipoReto.Izquierda)
                .SalaReto = Sala
                ' Guardar posición
                .LastPos = UserList(tUser.ArrayIndex).pos
            End With
            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_COMENZADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1967=¡Ha comenzado el reto!
            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_ADMITIR_DERROTA_ESCRIBE_ABANDONAR, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1968=Para admitir la derrota escribe /ABANDONAR.
        Next
    End With
    Retos.SalasLibres = Retos.SalasLibres - 1
    Call iniciarRonda(Sala)
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IniciarReto", Erl)
End Sub

Private Sub iniciarRonda(ByVal Sala As Integer)
    On Error GoTo iniciarRonda_Err
    Dim indiceJugador As Integer
    Dim tUser         As t_UserReference
    With Retos.Salas(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If IsValidUserRef(tUser) Then
                Call RevivirYLimpiar(tUser.ArrayIndex)
                ' Usando el número de ronda y el índice, decidimos el lado al que corresponde
                If (.Ronda + indiceJugador) Mod 2 = 1 Then
                    Call WarpToLegalPos(tUser.ArrayIndex, .PosIzquierda.Map, .PosIzquierda.x, .PosIzquierda.y, True)
                Else
                    Call WarpToLegalPos(tUser.ArrayIndex, .PosDerecha.Map, .PosDerecha.x, .PosDerecha.y, True)
                End If
                If Retos.TiempoConteo > 0 Then
                    UserList(tUser.ArrayIndex).Counters.CuentaRegresiva = Retos.TiempoConteo
                    Call WriteStopped(tUser.ArrayIndex, True)
                End If
                Call WriteLocaleMsg(tUser.ArrayIndex, MSG_COMIENZA_RONDA_N, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, .Ronda) ' Msg1969=Comienza la ronda Nº¬1
            End If
        Next
    End With
    Exit Sub
iniciarRonda_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.iniciarRonda", Erl)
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
    Dim nombres       As String
    With Retos.Salas(Sala)
        If Equipo = e_EquipoReto.Derecha Then
            .Puntaje = .Puntaje + 1
        Else
            .Puntaje = .Puntaje - 1
        End If
        ' Si terminó la última ronda o algún equipo ya tiene las victorias necesarias
        If .EsDueloSangre Or .Ronda >= RONDAS_MAXIMAS Or Abs(.Puntaje) >= VICTORIAS_PARA_GANAR Then
            Call FinalizarReto(Sala, False)
            Exit Sub
        End If
        .Ronda = .Ronda + 1
        nombres = ArmarNombresEquipo(Sala, Equipo)
        For indiceJugador = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                Call WriteLocaleMsg(.Jugadores(indiceJugador).ArrayIndex, MSG_RONDA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, nombres) ' Msg1970=Esta ronda es para ¬1.
                Call WriteConsoleMsg(.Jugadores(indiceJugador).ArrayIndex, "", e_TextChannel.TEXTCHANNEL_EVENT, 0) ' Dejamos un espacio vertical
            End If
        Next
    End With
    Call iniciarRonda(Sala)
    Exit Sub
ProcesarRondaGanada_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ProcesarRondaGanada", Erl)
End Sub

Public Sub FinalizarReto(ByVal Sala As Integer, ByVal TiempoAgotado As Boolean)
    On Error GoTo FinalizarReto_Err
    Dim indiceJugador     As Integer
    Dim tUser             As t_UserReference
    Dim oroTotal          As Long
    Dim oroPorJugador     As Long
    Dim oroStr            As String
    Dim nombresIzquierda  As String
    Dim nombresDerecha    As String
    Dim eloTotalIzquierda As Long
    Dim eloTotalDerecha   As Long
    Dim winsIzquierda     As Long
    Dim winsDerecha       As Long
    Dim eloDiff           As Long
    Dim todosAptos        As Boolean
    Dim liberarSala       As Boolean
    Dim ganador           As e_EquipoReto
    If Retos.Salas(Sala).EsDueloSangre Then
        Call FinishBloodDuel(Sala)
        Exit Sub
    End If
    With Retos.Salas(Sala)
        ' Un reto se finaliza una sola vez: evita pagar el pozo de nuevo
        If .Fase <> e_FaseReto.EnJuego Then Exit Sub
        .Fase = e_FaseReto.Finalizando
        ' Calculamos el oro total del premio, descontando el impuesto
        OroTotal = .Apuesta * (UBound(.Jugadores) + 1)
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
            ' Empate: pagamos a todos los que no abandonaron y el ELO no da bonus
            oroPorJugador = oroTotal \ (UBound(.Jugadores) + 1)
            oroStr = PonerPuntos(oroPorJugador)
            For indiceJugador = 0 To UBound(.Jugadores)
                tUser = .Jugadores(indiceJugador)
                If IsValidUserRef(tUser) Then
                    UserList(tUser.ArrayIndex).Stats.GLD = UserList(tUser.ArrayIndex).Stats.GLD + oroPorJugador
                    Call WriteUpdateGold(tUser.ArrayIndex)
                    Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HAS_GANADO_MONEDAS_DE_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, OroStr) ' Has ganado X monedas de oro
                    If TiempoAgotado Then
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_AGOTADO_TIEMPO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1971=Se ha agotado el tiempo del reto.
                    End If
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    Call SacarDeReto(tUser.ArrayIndex)
                    Call DevolverPosAnterior(tUser.ArrayIndex)
                End If
            Next
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_VS_NINGUNO_PUDO_VENCER_RIVAL, nombresIzquierda & "¬" & nombresDerecha, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1670=Retos » ¬1 vs ¬2. Ninguno pudo vencer a su rival.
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
                        UserList(tUser.ArrayIndex).Stats.GLD = UserList(tUser.ArrayIndex).Stats.GLD + oroPorJugador
                        Call WriteUpdateGold(tUser.ArrayIndex)
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HAS_GANADO_MONEDAS_DE_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, OroStr) ' Has ganado X monedas de oro
                        If .CaenItems Then
                            ' Se queda en la sala para levantar los items
                            UserList(tUser.ArrayIndex).Counters.CuentaRegresiva = SIN_CUENTA_REGRESIVA
                            Call WarpToLegalPos(tUser.ArrayIndex, .PosIzquierda.Map, .PosIzquierda.x, .PosIzquierda.y, True)
                        Else
                            Call SacarDeReto(tUser.ArrayIndex)
                            Call DevolverPosAnterior(tUser.ArrayIndex)
                        End If
                    Else
                        If .CaenItems Then
                            Call TirarItemsEnPos(tUser.ArrayIndex, ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x, ((.PosDerecha.y - .PosIzquierda.y) \ 2) + .PosIzquierda.y)
                        End If
                        Call SacarDeReto(tUser.ArrayIndex)
                        Call DevolverPosAnterior(tUser.ArrayIndex)
                    End If
                End If
            Next
            Dim equipoGanador  As String
            Dim equipoPerdedor As String
            equipoGanador = IIf(ganador = e_EquipoReto.Izquierda, nombresIzquierda, nombresDerecha)
            equipoPerdedor = IIf(ganador = e_EquipoReto.Izquierda, nombresDerecha, nombresIzquierda)
            If UBound(.Jugadores) > 1 Then
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_EQUIPO_VENCIO_EQUIPO_QUEDO_BOTIN_MONEDAS, equipoGanador & "¬" & equipoPerdedor & "¬" & PonerPuntos(.Apuesta), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1671=Retos » El equipo ¬1 venció al equipo ¬2 y se quedó con el botín de: ¬3 monedas de oro.
            Else ' 1 vs 1
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_VENCIO_QUEDO_BOTIN_MONEDAS_ORO, equipoGanador & "¬" & equipoPerdedor & "¬" & PonerPuntos(.Apuesta), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1672=Retos » ¬1 venció a ¬2 y se quedó con el botín de: ¬3 monedas de oro.
            End If
            If .CaenItems Then
                Call IniciarDepositoItems(Sala)
            Else
                liberarSala = True
            End If
        End If
        ' Actualizamos el ELO de cada jugador, inspirados en `Algoritmo de 400`
        ' https://en.wikipedia.org/wiki/Elo_rating_system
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
    End With
    ' Liberamos al final y fuera del With: la cola puede arrancar otro reto en esta misma sala
    If liberarSala Then
        Call SalaLiberada(Sala)
    End If
    Exit Sub
FinalizarReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FinalizarReto", Erl)
    ' Si falló a mitad de camino, no dejamos la sala trabada (la fase ya impide pagar de nuevo)
    If Retos.Salas(Sala).Fase = e_FaseReto.Finalizando Then
        Call SalaLiberada(Sala)
    End If
End Sub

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
    Dim posX          As Byte
    Dim posY          As Byte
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
        For posX = .PosIzquierda.x To .PosDerecha.x
            For posY = .PosIzquierda.y To .PosDerecha.y
                Call EraseObj(GetMaxInvOBJ(), .PosIzquierda.map, posX, posY)
            Next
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
        .EnUso = False
        .Fase = e_FaseReto.Inactiva
    End With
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

Public Function PuedeReto(ByVal UserIndex As Integer) As Boolean
    On Error GoTo PuedeReto_Err
    With UserList(UserIndex)
        If .flags.EnReto Then Exit Function
        If .flags.EnConsulta Then Exit Function
        If .pos.Map = 0 Or .pos.x = 0 Or .pos.y = 0 Then Exit Function
        If MapInfo(.pos.Map).Seguro = 0 Then Exit Function
        If .flags.EnTorneo Then Exit Function
        If .flags.Comerciando Then Exit Function
        If .flags.jugando_captura = 1 Then Exit Function
        If MapData(.pos.x, .pos.y, .pos.Map).trigger = CARCEL Then Exit Function
    End With
    PuedeReto = True
    Exit Function
PuedeReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.PuedeReto", Erl)
End Function

Public Function PuedeRetoConMensaje(ByVal UserIndex As Integer) As Boolean
    On Error GoTo PuedeRetoConMensaje_Err
    With UserList(UserIndex)
        If .flags.EnReto Then
            Call WriteLocaleMsg(UserIndex, MSG_ENCUENTRAS_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1974=Ya te encuentras en un reto.
            Exit Function
        End If
        If .flags.EnConsulta Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_ACCEDER_RETO_CONSULTA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1975=No puedes acceder a un reto si estás en consulta.
            Exit Function
        End If
        If .flags.jugando_captura = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_JUGAR_RETO_ESTANDO_EVENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1976=No puedes jugar un reto estando en un evento.
            Exit Function
        End If
        If Not esCiudad(.pos.Map) Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_PARTICIPAR_RETO_MAPA_INSEGURO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1977=No puedes participar de un reto en un mapa inseguro.
            Exit Function
        End If
        If .flags.EnTorneo Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_IR_RETO_PARTICIPAS_TORNEO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1978=No puedes ir a un reto si participas de un torneo.
            Exit Function
        End If
        If MapData(.pos.x, .pos.y, .pos.Map).trigger = CARCEL Then
            Call WriteLocaleMsg(UserIndex, MSG_ENCARCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1979=¡Estás encarcelado!
            Exit Function
        End If
    End With
    PuedeRetoConMensaje = True
    Exit Function
PuedeRetoConMensaje_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.PuedeRetoConMensaje", Erl)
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
        If Not PuedeReto(Oferente) Then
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
            If Not PuedeReto(.Jugadores(i).CurIndex.ArrayIndex) Then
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


Private Sub ApplyAbandonPenalty(ByVal UserIndex As Integer, ByVal Sala As Integer, ByVal Equipo As e_EquipoReto)
    On Error GoTo ApplyAbandonPenalty_Err
    Dim rivalTeam As e_EquipoReto
    Dim lostElo   As Long
    With Retos.Salas(Sala)
        ' Con caída de items, los items del que abandona quedan en el centro de la sala para la fase de items
        If .CaenItems Then
            Call TirarItemsEnPos(UserIndex, ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x, ((.PosDerecha.y - .PosIzquierda.y) \ 2) + .PosIzquierda.y)
        End If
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
                Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " sangre " & SlotIndex & " fuera del mapa")
            ElseIf MapData(.SlotX(SlotIndex), .SlotY(SlotIndex), .Map).trigger <> e_Trigger.DUELO_SANGRE Then
                Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " sangre " & SlotIndex & " no tiene el trigger DUELO_SANGRE")
            End If
        Next
        If Not InMapBounds(.winnerPos.Map, .winnerPos.x, .winnerPos.y) Then
            Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " posicion de ganador invalida")
        End If
        If Not InMapBounds(.loserPos.Map, .loserPos.x, .loserPos.y) Then
            Call LogError("ModRetos.ValidateBloodDuelConfig: DueloSangre" & DuelIndex & " posicion de perdedor invalida")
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
            waitSecondsStr = CStr(BLOOD_DUEL_WAIT_SECONDS)
            Call WriteLocaleMsg(.Slots(.LastJoinedSlot).ArrayIndex, MSG_BLOOD_DUEL_ARE_YOU_READY, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, waitSecondsStr)
            Call WriteLocaleMsg(.Slots(BLOOD_DUEL_SLOT_COUNT + 1 - .LastJoinedSlot).ArrayIndex, MSG_BLOOD_DUEL_RIVAL_READY, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, waitSecondsStr)
            Exit Sub
        End If
        ' Vuelta del contador de ticks: se reinicia la referencia
        If currentTick < .StartTick Then
            .StartTick = currentTick
            Exit Sub
        End If
        If currentTick - .StartTick < BLOOD_DUEL_WAIT_SECONDS * MILLISECONDS_PER_SECOND Then Exit Sub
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
    IsBloodDuelRoom = Retos.Salas(Sala).EsDueloSangre
    Exit Function
IsBloodDuelRoom_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsBloodDuelRoom", Erl)
End Function

Private Function CanStandForBloodDuel(ByVal UserIndex As Integer) As Boolean
    On Error GoTo CanStandForBloodDuel_Err
    If UserList(UserIndex).flags.Muerto <> 0 Then Exit Function
    If EsGM(UserIndex) Then Exit Function
    If Not PuedeReto(UserIndex) Then Exit Function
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
        If Not Retos.Salas(Sala).EnUso Then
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
    Dim Sala          As Integer
    Dim indiceJugador As Integer
    ' Sin sala libre no arranca: siguen parados y el conteo vuelve a correr
    If Not HasBloodDuelFee(FirstUserIndex) Or Not HasBloodDuelFee(SecondUserIndex) Then Exit Sub
    Sala = FindFreeChallengeRoom()
    If Sala = 0 Then Exit Sub
    With Retos.Salas(Sala)
        .TamañoEquipoIzq = 1
        .TamañoEquipoDer = 1
        ReDim .Jugadores(0 To 1)
        Call SetUserRef(.Jugadores(0), FirstUserIndex)
        Call SetUserRef(.Jugadores(1), SecondUserIndex)
        .EnUso = True
        .Fase = e_FaseReto.EnJuego
        .TiempoItems = 0
        .Puntaje = 0
        .Ronda = 1
        .Apuesta = 0
        .PocionesMaximas = BLOOD_DUEL_NO_POTION_LIMIT
        .tiempoRestante = Retos.DuracionMaxima
        .CaenItems = False
        .EsDueloSangre = True
        .DueloSangreIndex = DuelIndex
        For indiceJugador = 0 To UBound(.Jugadores)
            Call PrepareBloodDuelPlayer(.Jugadores(indiceJugador).ArrayIndex, indiceJugador, Sala)
            Call ChargeBloodDuelFee(.Jugadores(indiceJugador).ArrayIndex)
        Next
    End With
    Retos.SalasLibres = Retos.SalasLibres - 1
    Call SetUserRef(BloodDuels(DuelIndex).Slots(1), 0)
    Call SetUserRef(BloodDuels(DuelIndex).Slots(2), 0)
    Call iniciarRonda(Sala)
    Exit Sub
StartBloodDuel_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.StartBloodDuel", Erl)
End Sub

Private Sub PrepareBloodDuelPlayer(ByVal UserIndex As Integer, ByVal PlayerSlot As Integer, ByVal Sala As Integer)
    On Error GoTo PrepareBloodDuelPlayer_Err
    With UserList(UserIndex)
        ' Si tenía una solicitud de reto pendiente, se cancela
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
        If .Counters.TimerBarra > 0 Then
            Call CancelPendingAction(UserIndex)
        End If
        .flags.EnReto = True
        .flags.EquipoReto = IIf(PlayerSlot Mod 2, e_EquipoReto.Derecha, e_EquipoReto.Izquierda)
        .flags.SalaReto = Sala
        .flags.LastPos = .pos
    End With
    Call WriteLocaleMsg(UserIndex, MSG_COMENZADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
    Exit Sub
PrepareBloodDuelPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.PrepareBloodDuelPlayer", Erl)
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
    With Retos.Salas(Sala)
        If .Fase <> e_FaseReto.EnJuego Then Exit Sub
        .Fase = e_FaseReto.Finalizando
        DuelIndex = .DueloSangreIndex
        ' Si se recargó Retos.dat durante el duelo, se vuelve a la posición anterior
        hasDuelConfig = (DuelIndex >= 1 And DuelIndex <= BloodDuelCount)
        If hasDuelConfig Then
            winnerPos = BloodDuels(DuelIndex).winnerPos
            loserPos = BloodDuels(DuelIndex).loserPos
        End If
        ' Empate solo si se agota el tiempo: ambos vuelven vivos a la posición del ganador
        esEmpate = (.Puntaje = 0)
        ganador = ObtenerGanador(Sala)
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
        .EsDueloSangre = False
        .DueloSangreIndex = 0
    End With
    Call SalaLiberada(Sala)
    Exit Sub
FinishBloodDuel_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FinishBloodDuel", Erl)
    If Retos.Salas(Sala).Fase = e_FaseReto.Finalizando Then
        Retos.Salas(Sala).EsDueloSangre = False
        Retos.Salas(Sala).DueloSangreIndex = 0
        Call SalaLiberada(Sala)
    End If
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

Private Function HasBloodDuelFee(ByVal UserIndex As Integer) As Boolean
    On Error GoTo HasBloodDuelFee_Err
    HasBloodDuelFee = (UserList(UserIndex).Stats.GLD >= BloodDuelFee)
    Exit Function
HasBloodDuelFee_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.HasBloodDuelFee", Erl)
End Function

Private Sub RejectBloodDuelForFee(ByVal DuelIndex As Integer, ByVal SlotIndex As Byte, ByVal UserIndex As Integer)
    On Error GoTo RejectBloodDuelForFee_Err
    With BloodDuels(DuelIndex)
        ' Se avisa una sola vez por llegada, no en cada tick
        If .RejectedUser(SlotIndex) <> UserIndex Then
            Call WriteLocaleMsg(UserIndex, MSG_BLOOD_DUEL_NOT_ENOUGH_GOLD, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(BloodDuelFee))
            .RejectedUser(SlotIndex) = UserIndex
        End If
        ' Si tenía la sangre tomada (gastó el oro estando parado), la pierde
        If IsValidUserRef(.Slots(SlotIndex)) Then
            If .Slots(SlotIndex).ArrayIndex = UserIndex Then
                Call SetUserRef(.Slots(SlotIndex), 0)
                .Counting = False
            End If
        End If
    End With
    Exit Sub
RejectBloodDuelForFee_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.RejectBloodDuelForFee", Erl)
End Sub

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
