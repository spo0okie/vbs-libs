'библиотека с функциями определения принадлежности к группе

'Надо пояснить что собственно тут происходит, т.к. я сначала думал что все понятно, а потом оказалось что не все так очевидно

'это глобальная переменная список групп пользователей/компьютеров в формате
'COMP1\group2
'COMP1\group2
'COMP1\		- наличие такой записи означает, что для этого объекта все группы уже загружены в словарь
'USER1\group1
'USER1\group2
'USER1\		- наличие такой записи означает, что для этого объекта все группы уже загружены в словарь
'он нужен для того чтобы сократить количество запросов к ЛДАП, т.к. для полного списка групп приходится долго
'обходить все дерево вложенных групп. И дапы избежать повторной подобной операции при проверке другой группы
'у польщзователя - мы сразу все кэшируем
Option explicit
Dim objGroupList: Set objGroupList = CreateObject("Scripting.Dictionary")
objGroupList.CompareMode = vbTextCompare 'это означает про при поиске в словаре регистр не будет иметь значения

Dim objSysInfo, strUserDN, strComputerDN, objUser, objComputer, adComputerInitError

' WSF может записать причину сбоя после открытия своего журнала.
On Error Resume Next
Set objSysInfo = CreateObject("ADSystemInfo")
If Err.Number <> 0 Then
	adComputerInitError = "CreateObject(ADSystemInfo): 0x" & Hex(Err.Number) & " " & Err.Description
Else
	' Ошибка чтения пользователя не должна прерывать поиск компьютера.
	strUserDN = Replace(objSysInfo.UserName, "/", "\/")
	Err.Clear
	strComputerDN = Replace(objSysInfo.ComputerName, "/", "\/")
	If Err.Number <> 0 Then
		adComputerInitError = "ADSystemInfo.ComputerName: 0x" & Hex(Err.Number) & " " & Err.Description
	End If
	Err.Clear

	If Len(strUserDN) > 0 Then
		Set objUser = getADObject(strUserDN)
	Else
		DebugMsg "Cant init AD USER object (" & strUserDN & ")"
	End If
	Err.Clear

	If Len(strComputerDN) > 0 Then
		Set objComputer = getADObject(strComputerDN)
		If Err.Number <> 0 Then
			adComputerInitError = "getADObject: 0x" & Hex(Err.Number) & " " & Err.Description
		End If
	ElseIf Len(adComputerInitError) = 0 Then
		adComputerInitError = "ADSystemInfo.ComputerName returned an empty DN"
	End If
End If
On Error GoTo 0

'Получаем объект из АД сначала через ГК, если не выщло то через ЛДАП
Function getADObject(ByVal strObjectDN)
	'MsgBox "GetAdObject: " & strObjectDN
	'Добавляем обратные слэши для экранирования
	strObjectDN = Replace(strObjectDN, "/", "\/")
	' Используем пути через GC:// что означает Глобальный Каталог 
	' (изначально было LDAP:// и жутко тормозило на RODC)
	' Кое где выскакивали ошибки "К указанному домену невозможно подключиться"
	' кто бы знал почему, но предположим, что проблема в GC
	' GC:// is faster and avoids RODC, but for user/computer it returns memberOf
	' containing only Universal groups - Global and Domain Local memberships
	' are not visible through GC. If memberOf comes back Empty, rebind via LDAP.
	Dim objResult, objClass, mo, objLDAP, bindError, bindSource, bindDescription
	On Error Resume Next
		Set objResult = GetObject("GC://" & strObjectDN)
		If Err Then
			Msg("Got err accessing GC://" & strObjectDN)
			Msg("Switchin to LDAP://" & strObjectDN)
			Err.Clear
			Set objResult = GetObject("LDAP://" & strObjectDN)
			If Err.Number <> 0 Then
			' Передаём вызывающему исходную ошибку LDAP, если оба провайдера недоступны.
			bindError = Err.Number
			bindSource = Err.Source
			bindDescription = Err.Description
			Msg "Got err accessing LDAP://" & strObjectDN
			On Error GoTo 0
			Err.Raise bindError, bindSource, bindDescription
		End If
		Else
			objClass = LCase(objResult.Class)
			If (objClass = "user" Or objClass = "computer") Then
				mo = objResult.memberOf
				If IsEmpty(mo) Then
					DebugMsg "getADObject: memberOf empty via GC, rebinding via LDAP: " & strObjectDN
					Err.Clear
					Set objLDAP = GetObject("LDAP://" & strObjectDN)
					If Err Then
						DebugMsg "getADObject: failed LDAP rebind for " & strObjectDN
					ElseIf Not (objLDAP Is Nothing) Then
						Set objResult = objLDAP
					End If
				End If
			End If
		End If
		Set getADObject = objResult
	On Error Goto 0 
	'Set getADObject = objResult
End Function

' Функция проверки принадлежности к группе.
' objADObject - объект пользователя или компьютера.
' strGroup - группа, принадлежность к которой проверяем.
' Возвращает True, если пользователь или компьютер является членом группы.
' Подпрограмма LoadGroups вызывается один раз для каждого уникального objADObject.
Function IsMember(ByVal objADObject, ByVal strGroup)
    
	DebugMsg "Checking membership of " & objADObject.sAMAccountName & " in " & strGroup
   
	'Если в словаре нет записи USERNAME\ - значит для него еще не загружали группы
	If (objGroupList.Exists(objADObject.sAMAccountName & "\") = False) Then
		'грузим группы для этого объекта
		Call LoadGroups(objADObject, objADObject)
		'ставим флажок USERNAME\
		objGroupList.Add objADObject.sAMAccountName & "\", True
	End If
	if (DEBUGMODE>1) then
		var_dump objGroupList
	end if
	'после загрузки словаря просто напросто проверяем, что в словаре есть искомая комбинация
	'пользователя и пароля USERNANE\groupname
	IsMember = objGroupList.Exists(objADObject.sAMAccountName & "\" & strGroup)
End Function



' Рекурсивная подпрограмма для заполнения словаря objGroupList группами.
' При первом вызове из функции IsMember оба параметра objPriADObject и objSubADObject
' указывают на объект пользователя или компьютера. При рекурсивных вызовах objPriADObject
' по-прежнему указывает на проверяемый объект, а objSubADObject - на объект группы.
' Словарь objGroupList хранит членство в группах отдельно для каждого пользователя/компьютера.
' Для каждой группы из коллекции MemberOf проверяем, есть ли она уже в словаре.
' Если нет - добавляем и рекурсивно вызываем эту подпрограмму для перебора
' вложенных групп. Предварительная проверка наличия в словаре необходима
' для предотвращения бесконечного цикла при "круговой" вложенности групп.
Sub LoadGroups(ByVal objPriADObject, ByVal objSubADObject)

	Dim colstrGroups, objGroup, j

	DebugMsg "LoadGroups: обработка объекта [" & objSubADObject.sAMAccountName & "] для [" & objPriADObject.sAMAccountName & "]"

        'группы первого уровня, в которые входит объект (без вложенности)
	colstrGroups = objSubADObject.memberOf
	' если объект никуда не входит то и проверять нечего
	If (IsEmpty(colstrGroups) = True) Then
		DebugMsg "LoadGroups: объект [" & objSubADObject.sAMAccountName & "] не состоит ни в одной группе (memberOf пуст)"
		Exit Sub
	End If
	
	'если нашлась одна (строка)
	If (TypeName(colstrGroups) = "String") Then
		DebugMsg "LoadGroups: найдена 1 группа (строка): " & colStrGroups
		Set objGroup = getADObject (colstrGroups)
		' если мы эту группу еще не загружали в словарь - грузим
		If (objGroupList.Exists(objPriADObject.sAMAccountName & "\" & objGroup.sAMAccountName) = False) Then
			DebugMsg "LoadGroups: добавляем группу [" & objGroup.sAMAccountName & "] для [" & objPriADObject.sAMAccountName & "]"
			objGroupList.Add objPriADObject.sAMAccountName & "\" & objGroup.sAMAccountName, True
			Call LoadGroups(objPriADObject, objGroup)
		Else
			DebugMsg "LoadGroups: группа [" & objGroup.sAMAccountName & "] уже есть в словаре, пропускаем (защита от кольцевой вложенности)"
        	End If
		Exit Sub
	End If

	' видимо в любом противном случае получается массив.
	DebugMsg "LoadGroups: найдено " & (UBound(colstrGroups) + 1) & " групп (массив)"
	For j = 0 To UBound(colstrGroups)
		DebugMsg "LoadGroups: обрабатываем группу [" & colStrGroups(j) & "]"
		Set objGroup = getADObject (colstrGroups(j))
		' если мы эту группу еще не загружали в словарь - грузим
		If (objGroupList.Exists(objPriADObject.sAMAccountName & "\" & objGroup.sAMAccountName) = False) Then
			DebugMsg "LoadGroups: добавляем группу [" & objGroup.sAMAccountName & "] для [" & objPriADObject.sAMAccountName & "]"
			objGroupList.Add objPriADObject.sAMAccountName & "\" & objGroup.sAMAccountName, True
			Call LoadGroups(objPriADObject, objGroup)
		Else
			DebugMsg "LoadGroups: группа [" & objGroup.sAMAccountName & "] уже есть в словаре, пропускаем (защита от кольцевой вложенности)"
		End If
	Next
End Sub
