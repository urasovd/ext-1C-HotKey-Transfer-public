#Requires -Version 5.1
# Integration test for WS_HotKeyTransfer. Run ONLY against test infobases: it creates catalog items
# and rewrites one document's movements and one information-register record on the target.
param(
    [Parameter(Mandatory = $true)] [string] $Server,
    [Parameter(Mandatory = $true)] [string] $SourceRef,
    [Parameter(Mandatory = $true)] [string] $TargetRef,
    [Parameter(Mandatory = $true)] [string] $TargetUrl,
    [Parameter(Mandatory = $true)] [string] $User,
    [Parameter(Mandatory = $true)] [string] $PasswordFile,
    # Часть setup меняет служебный вход и список адресов, поэтому идёт первой и отдельно.
    # Остальные части после неё можно запускать одновременно.
    [ValidateSet('all', 'setup', 'objects', 'registers', 'security')] [string] $Part = 'all'
)

$ErrorActionPreference = 'Stop'
$password = (Get-Content -LiteralPath $PasswordFile -Raw -Encoding UTF8).Trim()
$connector = New-Object -ComObject V83.COMConnector
$results = [System.Collections.Generic.List[object]]::new()
$flags = [Reflection.BindingFlags]

function G($o, $n) { , [System.__ComObject].InvokeMember($n, $flags::GetProperty, $null, $o, $null) }
function S($o, $n, $v) { [void][System.__ComObject].InvokeMember($n, $flags::SetProperty, $null, $o, @(, $v)) }
function M($o, $n, [object[]] $a = @()) {
    # PowerShell wraps values in PSObject, and COM rejects such wrappers as arguments.
    $plain = [object[]]::new($a.Count)
    for ($i = 0; $i -lt $a.Count; $i++) { if ($null -ne $a[$i]) { $plain[$i] = $a[$i].PSObject.BaseObject } }
    , [System.__ComObject].InvokeMember($n, $flags::InvokeMethod, $null, $o, $plain)
}

function Connect-Base([string] $ref) {
    , $connector.Connect("Srvr=`"$Server`";Ref=`"$ref`";Usr=`"$User`";Pwd=`"$password`"")
}

function New-Selection($v, [object[]] $values) {
    $list = M $v 'NewObject' @('Массив')
    foreach ($value in $values) { [void](M $list 'Добавить' @(, $value)) }
    , $list
}

function Get-Items($collection) {
    $count = M $collection 'Количество'
    for ($i = 0; $i -lt $count; $i++) { , (M $collection 'Получить' @($i)) }
}

function Add-Result([string] $test, [bool] $passed, [string] $detail = '') {
    $results.Add([pscustomobject]@{ Test = $test; Passed = $passed; Detail = ($detail.Replace($password, '***')) })
}

$section = 'setup'
function Invoke-Test([string] $test, [scriptblock] $body) {
    if ($Part -ne 'all' -and $Part -ne $script:section) { return }
    try { & $body } catch {
        $message = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
        Add-Result $test $false "$message @ $(($_.ScriptStackTrace -split "`n")[0..1] -join ' < ')"
    }
}

function Invoke-Check($v, $selection, [bool] $registers = $false, $rowChoice = $null) {
    if ($null -eq $rowChoice) { $rowChoice = M $v 'NewObject' @('Соответствие') }
    , (M (G $v 'WS_ТранспортСервер') 'Проверить' @($selection, $TargetUrl, '', $registers, $rowChoice))
}

function Invoke-Transfer($v, $selection, [string] $reason = '', $unchecked = $null, [bool] $versions = $false,
    [bool] $search = $false, $registers = $null, $forget = $null, $rowChoice = $null) {
    if ($null -eq $unchecked) { $unchecked = M $v 'NewObject' @('Массив') }
    if ($null -eq $registers) { $registers = M $v 'NewObject' @('Массив') }
    if ($null -eq $forget) { $forget = M $v 'NewObject' @('Массив') }
    if ($null -eq $rowChoice) { $rowChoice = M $v 'NewObject' @('Соответствие') }
    , (M (G $v 'WS_ТранспортСервер') 'Перенести' @($selection, $TargetUrl, '', $reason, $unchecked, $versions, $search, $registers, $forget, $rowChoice))
}

function Get-Versions($v, $ref) {
    $query = M $v 'NewObject' @('Запрос', 'ВЫБРАТЬ Версии.НомерВерсии КАК Номер, Версии.Комментарий КАК Комментарий, ПРЕДСТАВЛЕНИЕ(Версии.АвторВерсии) КАК Автор ИЗ РегистрСведений.ВерсииОбъектов КАК Версии ГДЕ Версии.Объект = &Объект УПОРЯДОЧИТЬ ПО Версии.НомерВерсии')
    [void](M $query 'УстановитьПараметр' @('Объект', $ref))
    $rows = M (M $query 'Выполнить') 'Выбрать'
    $list = @()
    while (M $rows 'Следующий') { $list += [pscustomobject]@{ Number = G $rows 'Номер'; Comment = [string](G $rows 'Комментарий'); Author = [string](G $rows 'Автор') } }
    , $list
}

function Get-Rows($check) { , @(Get-Items (G $check 'Строки')) }

function Get-RefByUuid($v, $managerName, $objectName, [string] $uuid) {
    $manager = G (G $v $managerName) $objectName
    , (M $manager 'ПолучитьСсылку' @((M $v 'NewObject' @('УникальныйИдентификатор', $uuid))))
}

function Test-Exists($ref) { $null -ne (M $ref 'ПолучитьОбъект') }

function Get-Uuid($v, $ref) { [string](M $v 'XMLСтрока' @(, $ref)) }

# Finds a hierarchical catalog where a parent and a child can be created, so the child
# has a reference the target does not have yet. Nothing here depends on the configuration.
function New-LinkedCatalogItems($v) {
    $suffix = Get-Date -Format 'yyyyMMdd_HHmmss'
    foreach ($catalog in @(Get-Items (G (G $v 'Метаданные') 'Справочники'))) {
        if (-not (G $catalog 'Иерархический')) { continue }
        if ((M (G $catalog 'Владельцы') 'Количество') -gt 0) { continue }
        $name = G $catalog 'Имя'
        $manager = G (G $v 'Справочники') $name
        try {
            $parent = M $manager 'СоздатьГруппу'
            S (G $parent 'ОбменДанными') 'Загрузка' $true
            S $parent 'Наименование' "HKT_PARENT_$suffix"
            [void](M $parent 'Записать')
            $child = M $manager 'СоздатьЭлемент'
            S (G $child 'ОбменДанными') 'Загрузка' $true
            S $child 'Наименование' "HKT_CHILD_$suffix"
            S $child 'Родитель' (G $parent 'Ссылка')
            [void](M $child 'Записать')
            return [pscustomobject]@{ Catalog = $name; Parent = (G $parent 'Ссылка'); Child = (G $child 'Ссылка') }
        } catch { continue }
    }
    throw 'No suitable hierarchical catalog found.'
}

function Find-DocumentWithMovements($v) {
    foreach ($document in @(Get-Items (G (G $v 'Метаданные') 'Документы'))) {
        $records = G $document 'Движения'
        if ((M $records 'Количество') -eq 0) { continue }
        $name = G $document 'Имя'
        $query = M $v 'NewObject' @('Запрос', "ВЫБРАТЬ ПЕРВЫЕ 20 Т.Ссылка КАК Ссылка ИЗ Документ.$name КАК Т ГДЕ Т.Проведен")
        $selection = M (M $query 'Выполнить') 'Выбрать'
        while (M $selection 'Следующий') {
            $ref = G $selection 'Ссылка'
            $movements = G (M $ref 'ПолучитьОбъект') 'Движения'
            foreach ($register in $records) {
                $registerName = G $register 'Имя'
                $set = G $movements $registerName
                [void](M $set 'Прочитать')
                $count = M $set 'Количество'
                if ($count -gt 0) {
                    return [pscustomobject]@{ Document = $name; Uuid = (Get-Uuid $v $ref); Ref = $ref; Register = $registerName; Count = $count }
                }
            }
        }
    }
    throw 'No posted document with movements found.'
}

# Independent register with a record whose whole key can be rebuilt from a query row.
function Find-RegisterRecord($v) {
    foreach ($register in @(Get-Items (G (G $v 'Метаданные') 'РегистрыСведений'))) {
        $name = G $register 'Имя'
        $dimensions = @(Get-Items (G $register 'Измерения') | ForEach-Object { G $_ 'Имя' })
        if ($dimensions.Count -eq 0) { continue }
        $query = M $v 'NewObject' @('Запрос', "ВЫБРАТЬ ПЕРВЫЕ 1 * ИЗ РегистрСведений.$name")
        $queryResult = M $query 'Выполнить'
        $columns = G $queryResult 'Колонки'
        if ($null -ne (M $columns 'Найти' @('Регистратор'))) { continue }
        $row = M $queryResult 'Выбрать'
        if (-not (M $row 'Следующий')) { continue }
        $key = @{}
        $supported = $true
        foreach ($dimension in $dimensions) {
            $value = G $row $dimension
            $key[$dimension] = $value
            if ($value -is [System.__ComObject]) {
                try { $supported = $supported -and ([string](M (M $value 'Метаданные') 'ПолноеИмя')) -match '^(Справочник|Документ)\.' } catch { $supported = $false }
            }
        }
        if (-not $supported) { continue }
        if ($null -ne (M $columns 'Найти' @('Период'))) { $key['Период'] = G $row 'Период' }
        return [pscustomobject]@{ Register = $name; Key = $key }
    }
    throw 'No independent register with records found.'
}

function New-Filtered-Set($v, [string] $register, [hashtable] $key) {
    $set = M (G (G $v 'РегистрыСведений') $register) 'СоздатьНаборЗаписей'
    $filter = G $set 'Отбор'
    foreach ($field in $key.Keys) { [void](M (G $filter $field) 'Установить' @(, $key[$field])) }
    , $set
}

function Get-PrimitiveField($v, $register) {
    foreach ($typeName in 'Число', 'Булево') {
        $type = (M (M (M $v 'NewObject' @('ОписаниеТипов', $typeName)) 'Типы') 'Получить' @(0))
        foreach ($collection in 'Ресурсы', 'Реквизиты') {
            foreach ($field in @(Get-Items (G $register $collection))) {
                $types = G $field 'Тип'
                if ((M (M $types 'Типы') 'Количество') -eq 1 -and (M $types 'СодержитТип' @(, $type))) { return [string](G $field 'Имя') }
            }
        }
    }
    ''
}

# Независимый регистр, где справочник стоит в ведущем измерении с не более чем 10 типами,
# и объект с числом записей в заданных пределах. Ничего не зависит от конфигурации.
# $withPrimitive — нужен ресурс или реквизит типа Число или Булево, который можно изменить в тесте.
function Find-ObjectRegisterSet($v, [int] $min, [int] $max, [bool] $withPrimitive = $false) {
    foreach ($register in @(Get-Items (G (G $v 'Метаданные') 'РегистрыСведений'))) {
        $name = G $register 'Имя'
        $independent = $null
        $field = if ($withPrimitive) { Get-PrimitiveField $v $register } else { '' }
        if ($withPrimitive -and -not $field) { continue }
        foreach ($dimension in @(Get-Items (G $register 'Измерения'))) {
            if (-not (G $dimension 'Ведущее')) { continue }
            $types = M (G $dimension 'Тип') 'Типы'
            if ((M $types 'Количество') -gt 10) { continue }
            $dimensionName = G $dimension 'Имя'
            try {
                # Режим записи через COM не сравнить: у регистра, подчинённого регистратору, есть колонка «Регистратор».
                if ($null -eq $independent) {
                    $probe = M (M $v 'NewObject' @('Запрос', "ВЫБРАТЬ ПЕРВЫЕ 0 * ИЗ РегистрСведений.$name")) 'Выполнить'
                    $independent = $null -eq (M (G $probe 'Колонки') 'Найти' @('Регистратор'))
                }
                if (-not $independent) { break }
                $filter = G (M (G (G $v 'РегистрыСведений') $name) 'СоздатьНаборЗаписей') 'Отбор'
                if ($null -eq (M $filter 'Найти' @($dimensionName))) { continue }
                $query = M $v 'NewObject' @('Запрос', "ВЫБРАТЬ ПЕРВЫЕ 20 Т.$dimensionName КАК Объект, КОЛИЧЕСТВО(*) КАК Записей ИЗ РегистрСведений.$name КАК Т СГРУППИРОВАТЬ ПО Т.$dimensionName ИМЕЮЩИЕ КОЛИЧЕСТВО(*) МЕЖДУ $min И $max")
                $rows = M (M $query 'Выполнить') 'Выбрать'
                while (M $rows 'Следующий') {
                    $object = G $rows 'Объект'
                    if ($object -isnot [System.__ComObject]) { continue }
                    $fullName = [string](M (M $object 'Метаданные') 'ПолноеИмя')
                    if ($fullName -notmatch '^Справочник\.') { continue }
                    if (M $object 'Пустая') { continue }
                    return [pscustomobject]@{ Register = $name; Dimension = $dimensionName; Ref = $object; Kind = $fullName; Catalog = $fullName.Split('.')[1]; Count = (G $rows 'Записей'); Field = $field }
                }
            } catch { continue }
        }
    }
    $null
}

function Get-RegisterRows($check, [string] $register, [string] $dimension) {
    $all = Get-Rows $check
    , @($all | Where-Object { [string](G $_ 'Register') -eq "РегистрСведений.$register" -and [string](G $_ 'Dimension') -eq $dimension })
}

function Get-TargetSetCount($found) {
    $targetRef = Get-RefByUuid $target 'Справочники' $found.Catalog (Get-Uuid $source $found.Ref)
    $set = M (G (G $target 'РегистрыСведений') $found.Register) 'СоздатьНаборЗаписей'
    [void](M (G (G $set 'Отбор') $found.Dimension) 'Установить' @(, $targetRef))
    [void](M $set 'Прочитать')
    M $set 'Количество'
}

function Clear-TargetSet($found) {
    $targetRef = Get-RefByUuid $target 'Справочники' $found.Catalog (Get-Uuid $source $found.Ref)
    $set = M (G (G $target 'РегистрыСведений') $found.Register) 'СоздатьНаборЗаписей'
    [void](M (G (G $set 'Отбор') $found.Dimension) 'Установить' @(, $targetRef))
    S (G $set 'ОбменДанными') 'Загрузка' $true
    [void](M $set 'Записать')
}

function Get-RememberedRegisters($v, [string] $kind) {
    , @(Get-Items (M (G $v 'WS_ОкружениеСервер') 'ВыборРегистров' @($kind)) | ForEach-Object { [string]$_ })
}

# Изменения собираются из JSON, как их получает приёмник: структура, собранная через COM,
# не распознаётся кодом расширения как структура.
function Set-RememberedRegisters($v, [string] $kind, [string[]] $checked, [string[]] $unchecked) {
    $quote = { param($items) ($items | ForEach-Object { '"' + $_ + '"' }) -join ',' }
    $json = '[{"Object":"' + $kind + '","Checked":[' + (& $quote $checked) + '],"Unchecked":[' + (& $quote $unchecked) + ']}]'
    $changes = M (G $v 'WS_СериализацияСервер') 'СообщениеИзJSON' @($json)
    [void](M (G $v 'WS_ОкружениеСервер') 'ОбъединитьВыборРегистров' @(, $changes))
}

$source = Connect-Base $SourceRef
$target = Connect-Base $TargetRef

Invoke-Test 'Reception enabled on target' {
    [void](M (G $target 'WS_ОкружениеСервер') 'ВключитьПриём')
    Add-Result 'Reception enabled on target' (M (G $target 'WS_ОкружениеСервер') 'ПриёмВключён')
}

Invoke-Test 'Reception repairs a missing Users item' {
    $environment = G $target 'WS_ОкружениеСервер'
    if ($null -eq (M (G $target 'Метаданные') 'НайтиПоПолномуИмени' @('Справочник.Пользователи'))) {
        Add-Result 'Reception repairs a missing Users item' $true 'no Users catalog'
        return
    }
    $gateUser = M (G $target 'ПользователиИнформационнойБазы') 'НайтиПоИмени' @([string](M $environment 'ИмяСлужебногоПользователя'))
    $item = M (G (G $target 'Справочники') 'Пользователи') 'НайтиПоРеквизиту' @('ИдентификаторПользователяИБ', (G $gateUser 'УникальныйИдентификатор'))
    if (-not (M $item 'Пустая')) {
        $object = M $item 'ПолучитьОбъект'
        S (G $object 'ОбменДанными') 'Загрузка' $true
        [void](M $object 'Удалить')
    }
    $broken = -not (M $environment 'ПриёмНастроенПолностью')
    [void](M $environment 'ВключитьПриём')
    $repaired = [bool](M $environment 'ПриёмНастроенПолностью')
    Add-Result 'Reception repairs a missing Users item' ($broken -and $repaired) "detected=$broken repaired=$repaired"
}

Invoke-Test 'Reception repairs a login disabled by BSP' {
    $environment = G $target 'WS_ОкружениеСервер'
    $gateUser = M (G $target 'ПользователиИнформационнойБазы') 'НайтиПоИмени' @([string](M $environment 'ИмяСлужебногоПользователя'))
    # Так БСП выключает вход неактивному пользователю: снимает стандартную аутентификацию.
    S $gateUser 'АутентификацияСтандартная' $false
    [void](M $gateUser 'Записать')
    $broken = [string](M $environment 'ПроблемаПриёма')
    [void](M $environment 'ВключитьПриём')
    $gateUser = M (G $target 'ПользователиИнформационнойБазы') 'НайтиПоИмени' @([string](M $environment 'ИмяСлужебногоПользователя'))
    $loginBack = [bool](G $gateUser 'АутентификацияСтандартная')
    $after = [string](M $environment 'ПроблемаПриёма')
    Add-Result 'Reception repairs a login disabled by BSP' ($broken -ne '' -and $loginBack -and $after -eq '') "detected='$broken' login=$loginBack after='$after'"
}

Invoke-Test 'Gate password is random and rotates' {
    $targetEnvironment = G $target 'WS_ОкружениеСервер'
    $sourceEnvironment = G $source 'WS_ОкружениеСервер'
    $first = [string](M $targetEnvironment 'ПарольСлужебногоПользователя')
    [void](M $targetEnvironment 'СоздатьНовыйПарольСлужебногоВхода')
    $second = [string](M $targetEnvironment 'ПарольСлужебногоПользователя')
    $changed = $first -ne $second -and $second.Length -ge 60

    # Источник со старым паролем не должен войти: приёмник отклоняет служебный вход.
    # Пароль каждый раз новый: база может запрещать недавно использованные.
    [void](M $sourceEnvironment 'УстановитьПарольСлужебногоВхода' @("Stale-$([guid]::NewGuid().ToString('N'))-1"))
    $refused = M (G $source 'WS_ТранспортСервер') 'СохранитьАдресРабочейБазы' @($TargetUrl)
    $refusedByGate = [string]$refused -match 'служебный вход'

    [void](M $sourceEnvironment 'УстановитьПарольСлужебногоВхода' @($second))
    # Повторное сохранение того же пароля не должно упасть на запрете недавних паролей.
    [void](M $sourceEnvironment 'УстановитьПарольСлужебногоВхода' @($second))
    $accepted = [string](M (G $source 'WS_ТранспортСервер') 'СохранитьАдресРабочейБазы' @($TargetUrl))
    $passedGate = $accepted -notmatch 'служебный вход' -and $accepted -match 'не рабочая база'
    Add-Result 'Gate password is random and rotates' ($changed -and $refusedByGate -and $passedGate) "changed=$changed refused=$refusedByGate accepted=$passedGate"
}

Invoke-Test 'Base name detection' {
    $environment = G $source 'WS_ОкружениеСервер'
    $wrong = @()
    foreach ($case in @(@('base_dev', $true), @('copy_base', $true), @('sales_dev_ivanov', $true), @('test', $true), @('dev01', $true), @('база-копия', $true),
            @('devices', $false), @('kopeyka', $false), @('contest_base', $false), @('sales_main', $false))) {
        if ([bool](M $environment 'ЭтоИмяКопии' @($case[0])) -ne $case[1]) { $wrong += $case[0] }
    }
    Add-Result 'Base name detection' ($wrong.Count -eq 0) "wrong=$($wrong -join ',')"
}

Invoke-Test 'Extension version is reported' {
    $sourceVersion = [string](M (G $source 'WS_ОкружениеСервер') 'ВерсияРасширения')
    $targetVersion = [string](M (G $target 'WS_ОкружениеСервер') 'ВерсияРасширения')
    Add-Result 'Extension version is reported' ($sourceVersion -match '^\d+\.\d+\.\d+$' -and $sourceVersion -eq $targetVersion) "source=$sourceVersion target=$targetVersion"
}

Invoke-Test 'Production address rule' {
    $environment = G $source 'WS_ОкружениеСервер'
    $rule = { param($thisType, $targetType, $targetId) [string](M $environment 'ОшибкаАдресаРабочейБазы' @($thisType, 'this', $targetType, $targetId)) }
    $ok = (& $rule 'production' 'production' 'this') -eq '' -and (& $rule 'production' 'production' 'other') -ne '' -and
        (& $rule 'test' 'production' 'prod') -eq '' -and (& $rule 'test' 'test' 'other') -ne ''
    $rejected = [string](M (G $source 'WS_ТранспортСервер') 'СохранитьАдресРабочейБазы' @($TargetUrl))
    Add-Result 'Production address rule' ($ok -and $rejected -ne '') "rule=$ok rejectedCopy=$rejected"
}

Invoke-Test 'Saved production address is offered' {
    $environment = G $source 'WS_ОкружениеСервер'
    $transport = G $source 'WS_ТранспортСервер'
    $sample = 'http://hkt-test.invalid/base'
    [void](M $environment 'ЗаписатьАдресРабочейБазы' @($sample))
    try {
        $stored = [string](M $environment 'АдресРабочейБазы')
        $offered = @(Get-Items (M $transport 'АдресаДляВыбора')) -contains $sample
    } finally {
        [void](M $transport 'СохранитьАдресРабочейБазы' @(''))
    }
    $cleared = [string](M $environment 'АдресРабочейБазы')
    Add-Result 'Saved production address is offered' ($stored -eq $sample -and $offered -and $cleared -eq '') "stored=$stored offered=$offered cleared='$cleared'"
}

Invoke-Test 'Address list is bound to the base' {
    $sourceKey = [string](M (G $source 'WS_ТранспортСервер') 'КлючАдресов')
    $targetKey = [string](M (G $target 'WS_ТранспортСервер') 'КлючАдресов')
    Add-Result 'Address list is bound to the base' ($sourceKey -ne $targetKey -and $sourceKey -match ([regex]::Escape($SourceRef) + '$')) "source=$sourceKey target=$targetKey"
}

$section = 'objects'
Invoke-Test 'Full list is shown before transfer' {
    $script:linked = New-LinkedCatalogItems $source
    $selection = New-Selection $source @($linked.Child)
    $check = Invoke-Check $source $selection
    $rows = Get-Rows $check
    $parentRow = $rows | Where-Object { G $_ 'Related' } | Select-Object -First 1
    $script:parentKey = [string](G $parentRow 'Key')
    $edges = M (G $parentRow 'Parents') 'Количество'
    Add-Result 'Full list is shown before transfer' ((G $check 'Успешно') -and $rows.Count -eq 2 -and (G $parentRow 'Action') -eq 'create' -and $edges -eq 1) "catalog=$($linked.Catalog) rows=$($rows.Count) edges=$edges err=$(G $check 'Ошибка')"

    $serialization = G $source 'WS_СериализацияСервер'
    $opened = M $serialization 'ЗначениеПоКлючу' @($parentKey, $selection)
    $missingKey = ($parentKey -split '/')[0] + '/' + [guid]::NewGuid().ToString()
    $absent = M $serialization 'ЗначениеПоКлючу' @($missingKey, $selection)
    $sameObject = $null -ne $opened -and (Get-Uuid $source $opened) -eq (Get-Uuid $source $linked.Parent)
    Add-Result 'Row opens its object' ($sameObject -and $null -eq $absent) "same=$sameObject absentIsEmpty=$($null -eq $absent)"
}

Invoke-Test 'Related objects are found both ways' {
    $related = G $source 'WS_СвязанныеОбъектыСервер'
    $parents = New-Selection $source @($linked.Parent)
    $table = "Справочник.$($linked.Catalog)"
    $description = Get-Items (M $related 'ТаблицыПоиска' @(, $parents)) | Where-Object { (G $_ 'Таблица') -eq $table } | Select-Object -First 1
    $found = @(Get-Items (G (M $related 'НайтиВТаблице' @($description, $parents, 20, [datetime]'0100-01-01')) 'Объекты'))
    $childKey = Get-Uuid $source $linked.Child
    $back = @($found | Where-Object { (Get-Uuid $source (G $_ 'Ссылка')) -eq $childKey })
    $own = @(Get-Items (M $related 'УказанныеВОбъекте' @(, $linked.Child)) | Where-Object { [string](G $_ 'Ключ') -eq $parentKey })
    Add-Result 'Related objects are found both ways' ($back.Count -eq 1 -and (G $back[0] 'Где') -and $own.Count -eq 1) "found=$($found.Count) own=$($own.Count)"
}

Invoke-Test 'Only checked objects are written' {
    $selection = New-Selection $source @($linked.Child)
    $unchecked = New-Selection $source @($parentKey)
    $transfer = Invoke-Transfer $source $selection '' $unchecked
    $child = Test-Exists (Get-RefByUuid $target 'Справочники' $linked.Catalog (Get-Uuid $source $linked.Child))
    $parent = Test-Exists (Get-RefByUuid $target 'Справочники' $linked.Catalog (Get-Uuid $source $linked.Parent))
    Add-Result 'Only checked objects are written' ((G $transfer 'Записано') -and $child -and -not $parent) "child=$child parent=$parent err=$(G $transfer 'Ошибка')"
}

Invoke-Test 'Related object written when checked' {
    $selection = New-Selection $source @($linked.Child)
    $transfer = Invoke-Transfer $source $selection
    $parent = Test-Exists (Get-RefByUuid $target 'Справочники' $linked.Catalog (Get-Uuid $source $linked.Parent))
    Add-Result 'Related object written when checked' ((G $transfer 'Записано') -and $parent) "err=$(G $transfer 'Ошибка')"
}

Invoke-Test 'Repeated selection gives one row' {
    $rows = Get-Rows (Invoke-Check $source (New-Selection $source @($linked.Child, $linked.Child)))
    Add-Result 'Repeated selection gives one row' ($rows.Count -eq 1) "rows=$($rows.Count)"
}

Invoke-Test 'Object versions give their objects once' {
    if ($null -eq (M (G $source 'Метаданные') 'НайтиПоПолномуИмени' @('РегистрСведений.ВерсииОбъектов'))) {
        Add-Result 'Object versions give their objects once' $true 'no ВерсииОбъектов register'
        return
    }
    $text = 'ВЫБРАТЬ ПЕРВЫЕ 2 Версии.Объект КАК Объект, Версии.НомерВерсии КАК НомерВерсии ИЗ РегистрСведений.ВерсииОбъектов КАК Версии ' +
        'ГДЕ Версии.Объект В (ВЫБРАТЬ ПЕРВЫЕ 1 Т.Объект ИЗ РегистрСведений.ВерсииОбъектов КАК Т ' +
        'СГРУППИРОВАТЬ ПО Т.Объект ИМЕЮЩИЕ КОЛИЧЕСТВО(*) > 1)'
    $rowsQuery = M (M (M $source 'NewObject' @('Запрос', $text)) 'Выполнить') 'Выбрать'
    $keys = @()
    while (M $rowsQuery 'Следующий') {
        $keyStructure = M $source 'NewObject' @('Структура')
        [void](M $keyStructure 'Вставить' @('Объект', (G $rowsQuery 'Объект')))
        [void](M $keyStructure 'Вставить' @('НомерВерсии', (G $rowsQuery 'НомерВерсии')))
        $keys += M (G (G $source 'РегистрыСведений') 'ВерсииОбъектов') 'СоздатьКлючЗаписи' @(, $keyStructure)
    }
    if ($keys.Count -lt 2) {
        Add-Result 'Object versions give their objects once' $true 'no object with two versions'
        return
    }
    $selection = New-Selection $source $keys
    $fields = @(Get-Items (M (G $source 'WS_ТранспортСервер') 'ПоляСсылокРегистра' @(, $selection)) | ForEach-Object { G $_ 'Имя' })
    $transport = G $source 'WS_ТранспортСервер'
    $storage = G $source 'ХранилищеОбщихНастроек'
    $fieldList = M $transport 'ПоляСсылокРегистра' @(, $selection)
    [void](M $storage 'Удалить' @('WS_HotKeyTransfer', 'ПолеОбъекта|РегистрСведений.ВерсииОбъектов', $null))
    $default = [string](M $transport 'ПолеОбъектаПоУмолчанию' @($selection, $fieldList))
    [void](M $transport 'ЗапомнитьПолеОбъекта' @($selection, ''))
    $remembered = [string](M $transport 'ПолеОбъектаПоУмолчанию' @($selection, $fieldList))
    [void](M $storage 'Удалить' @('WS_HotKeyTransfer', 'ПолеОбъекта|РегистрСведений.ВерсииОбъектов', $null))
    Add-Result 'Object field is the default and the choice is kept' ($default -eq 'Объект' -and $remembered -eq '') "default='$default' afterRecordsChosen='$remembered'"
    $check = M (G $source 'WS_ТранспортСервер') 'Проверить' @($selection, $TargetUrl, 'Объект')
    $allRows = Get-Rows $check
    $selected = @($allRows | Where-Object { -not (G $_ 'Related') })
    Add-Result 'Object versions give their objects once' (($fields -contains 'Объект') -and $selected.Count -eq 1) "fields=$($fields -join ',') selectedRows=$($selected.Count) err=$(G $check 'Ошибка')"
}

Invoke-Test 'Identical object is unchanged' {
    $rows = Get-Rows (Invoke-Check $source (New-Selection $source @($linked.Child)))
    $action = G $rows[0] 'Action'
    Add-Result 'Identical object is unchanged' ($rows.Count -eq 1 -and $action -eq 'unchanged') "rows=$($rows.Count) action=$action changes=$(G $rows[0] 'Changes')"
}

$section = 'setup'
Invoke-Test 'Address list follows check and transfer' {
    if ($null -eq $linked) { $script:linked = New-LinkedCatalogItems $source }
    $transport = G $source 'WS_ТранспортСервер'
    $storage = G $source 'ХранилищеОбщихНастроек'
    $key = [string](M $transport 'КлючАдресов')
    $saved = M $transport 'ПолучитьАдреса'
    $sample = 'http://hkt-test.invalid/base'
    $selection = New-Selection $source @($linked.Child)
    try {
        [void](M $storage 'Сохранить' @('WS_HotKeyTransfer', $key, (New-Selection $source @($sample))))
        [void](Invoke-Check $source $selection)
        $afterCheck = @(Get-Items (M $transport 'ПолучитьАдреса')) -join '|'
        [void](M $storage 'Сохранить' @('WS_HotKeyTransfer', $key, (New-Selection $source @('http://first.invalid/base'))))
        [void](M $transport 'Проверить' @($selection, $sample, ''))
        $afterFailure = @(Get-Items (M $transport 'ПолучитьАдреса')) -join '|'
        [void](M $storage 'Сохранить' @('WS_HotKeyTransfer', $key, (New-Selection $source @($sample, $TargetUrl))))
        [void](Invoke-Transfer $source $selection)
        $afterTransfer = @(Get-Items (M $transport 'ПолучитьАдреса')) -join '|'
    } finally {
        [void](M $storage 'Сохранить' @('WS_HotKeyTransfer', $key, $saved))
    }
    $ok = $afterCheck -eq "$sample|$TargetUrl" -and $afterFailure -eq 'http://first.invalid/base' -and $afterTransfer -eq "$TargetUrl|$sample"
    Add-Result 'Address list follows check and transfer' $ok "check=$afterCheck failure=$afterFailure transfer=$afterTransfer"
}

$section = 'objects'
Invoke-Test 'Changed fields are named' {
    $object = M $linked.Child 'ПолучитьОбъект'
    S (G $object 'ОбменДанными') 'Загрузка' $true
    S $object 'Наименование' ("HKT_CHANGED_" + (Get-Date -Format 'HHmmss'))
    [void](M $object 'Записать')
    $rows = Get-Rows (Invoke-Check $source (New-Selection $source @($linked.Child)))
    $changes = [string](G $rows[0] 'Changes')
    Add-Result 'Changed fields are named' ((G $rows[0] 'Action') -eq 'update' -and $changes -eq 'Наименование') "changes=$changes"
}

Invoke-Test 'Comparison shows both values' {
    $object = M $linked.Child 'ПолучитьОбъект'
    $before = [string](G $object 'Наименование')
    S (G $object 'ОбменДанными') 'Загрузка' $true
    $name = "HKT_COMPARE_" + (Get-Date -Format 'HHmmss')
    S $object 'Наименование' $name
    [void](M $object 'Записать')
    $targetRef = Get-RefByUuid $target 'Справочники' $linked.Catalog (Get-Uuid $source $linked.Child)
    $there = [string](G (M $targetRef 'ПолучитьОбъект') 'Наименование')
    $result = M (G $source 'WS_ТранспортСервер') 'Сравнить' @($linked.Child, $TargetUrl)
    $different = @(Get-Items (G $result 'Реквизиты') | Where-Object { G $_ 'Отличается' })
    $after = [string](G (M $targetRef 'ПолучитьОбъект') 'Наименование')
    S $object 'Наименование' $before
    [void](M $object 'Записать')
    Add-Result 'Comparison shows both values' ($different.Count -eq 1 -and (G $different[0] 'Здесь') -eq $name -and
        (G $different[0] 'Там') -eq $there -and $after -eq $there) "differ=$(($different | ForEach-Object { [string](G $_ 'Поле') }) -join ',') err=$(G $result 'Ошибка')"
}

Invoke-Test 'Versions with author and reason are optional' {
    $metadata = G $target 'Метаданные'
    if ($null -eq (M (G $metadata 'ОбщиеМодули') 'Найти' @('ВерсионированиеОбъектов')) -or -not (M $target 'ПолучитьФункциональнуюОпцию' @('ИспользоватьВерсионированиеОбъектов'))) {
        Add-Result 'Versions with author and reason are optional' $true 'versioning is off on target: skipped'
        return
    }
    $versioning = G $target 'ВерсионированиеОбъектов'
    $catalogName = "Справочник.$($linked.Catalog)"
    $wasOn = [bool](M $versioning 'ВключеноВерсионированиеОбъекта' @($catalogName))
    if (-not $wasOn) { [void](M $versioning 'ВключитьВерсионированиеОбъекта' @($catalogName)) }
    try {
        $targetChild = Get-RefByUuid $target 'Справочники' $linked.Catalog (Get-Uuid $source $linked.Child)
        $before = (Get-Versions $target $targetChild).Count
        $reason = "HKT version test $(Get-Date -Format 'HHmmss')"
        $object = M $linked.Child 'ПолучитьОбъект'
        S (G $object 'ОбменДанными') 'Загрузка' $true
        S $object 'Наименование' ("HKT_VER_" + (Get-Date -Format 'HHmmss'))
        [void](M $object 'Записать')
        $transfer = Invoke-Transfer $source (New-Selection $source @($linked.Child)) $reason $null $true
        $withVersions = Get-Versions $target $targetChild
        $last = $withVersions | Select-Object -Last 1
        $created = (G $transfer 'Записано') -and $withVersions.Count -gt $before -and $last.Comment.Contains($reason) -and $last.Comment.Contains('Перенос из') -and $last.Author -ne '' -and $last.Author -notmatch 'служебный'

        S $object 'Наименование' ("HKT_NOVER_" + (Get-Date -Format 'HHmmss'))
        [void](M $object 'Записать')
        $quiet = Invoke-Transfer $source (New-Selection $source @($linked.Child)) $reason $null $false
        $afterQuiet = (Get-Versions $target $targetChild).Count
        $silent = (G $quiet 'Записано') -and $afterQuiet -eq $withVersions.Count

        $fresh = New-LinkedCatalogItems $source
        $freshTransfer = Invoke-Transfer $source (New-Selection $source @($fresh.Child)) $reason $null $true
        $freshVersions = Get-Versions $target (Get-RefByUuid $target 'Справочники' $fresh.Catalog (Get-Uuid $source $fresh.Child))
        $newObject = (G $freshTransfer 'Записано') -and $freshVersions.Count -ge 1 -and ($freshVersions | Select-Object -Last 1).Comment.Contains($reason)

        Add-Result 'Versions with author and reason are optional' ($created -and $silent -and $newObject) "existing: $before->$($withVersions.Count) author='$($last.Author)' comment='$($last.Comment)'; off: $($withVersions.Count)->$afterQuiet; new: $($freshVersions.Count) err=$(G $transfer 'Ошибка') $(G $freshTransfer 'Ошибка')"
    } finally {
        if (-not $wasOn) {
            $never = G (G $target 'Перечисления') 'ВариантыВерсионированияОбъектов'
            [void](M $versioning 'ЗаписатьНастройкуВерсионированияПоОбъекту' @($catalogName, (G $never 'НеВерсионировать')))
        }
    }
}

Invoke-Test 'Posted document restores movements' {
    $found = Find-DocumentWithMovements $source
    $targetRef = Get-RefByUuid $target 'Документы' $found.Document $found.Uuid
    if (Test-Exists $targetRef) {
        $set = G (G (M $targetRef 'ПолучитьОбъект') 'Движения') $found.Register
        [void](M $set 'Прочитать')
        [void](M $set 'Очистить')
        S (G $set 'ОбменДанными') 'Загрузка' $true
        [void](M $set 'Записать')
    }
    $selection = New-Selection $source @($found.Ref)
    $before = Get-Rows (Invoke-Check $source $selection)
    $changes = [string](G $before[0] 'Changes')
    $transfer = Invoke-Transfer $source $selection
    $object = M $targetRef 'ПолучитьОбъект'
    $set = G (G $object 'Движения') $found.Register
    [void](M $set 'Прочитать')
    $after = M $set 'Количество'
    $repeat = Get-Rows (Invoke-Check $source $selection)
    Add-Result 'Posted document restores movements' ((G $transfer 'Записано') -and $after -eq $found.Count -and (G $object 'Проведен') -and $changes -match 'движения') "doc=$($found.Document) register=$($found.Register) expected=$($found.Count) actual=$after changes=$changes err=$(G $transfer 'Ошибка')"
    $script:documentName = $found.Document
    Add-Result 'No false differences after transfer' ((G $repeat[0] 'Action') -eq 'unchanged') "action=$(G $repeat[0] 'Action') changes=$(G $repeat[0] 'Changes')"
}

Invoke-Test 'Comparison can show equal rows' {
    # Документ после переноса совпадает, поэтому все его строки должны быть показаны как совпавшие.
    $found = Find-DocumentWithMovements $source
    $result = M (G $source 'WS_ТранспортСервер') 'Сравнить' @($found.Ref, $TargetUrl)
    $wrong = 0; $rows = 0; $register = 0
    foreach ($table in @(Get-Items (G $result 'Таблицы'))) {
        $equal = [int](G $table 'Совпадает')
        $shown = [int](M (G (M (G $source 'WS_СравнениеСервер') 'СовпавшееТаблицы' @(, $table)) 'Совпавшие') 'Количество')
        if ($shown -ne [Math]::Min(300, $equal)) { $wrong++ }
        if ([string](G $table 'ИмяМетаданных') -like "*$($found.Register)") { $register = $equal }
        $rows += $shown
    }
    Add-Result 'Comparison can show equal rows' ($wrong -eq 0 -and $rows -gt 0 -and $register -eq $found.Count) "doc=$($found.Document) rows=$rows movements=$register/$($found.Count) wrong=$wrong err=$(G $result 'Ошибка')"
}
Invoke-Test 'Transfer is recorded in the event log' {
    $events = M $target 'NewObject' @('ТаблицаЗначений')
    $filter = M $target 'NewObject' @('Структура')
    [void](M $filter 'Вставить' @('СобытиеНачала', (Get-Date).AddMinutes(-15)))
    $eventNames = M $target 'NewObject' @('Массив')
    [void](M $eventNames 'Добавить' @('WS_HotKeyTransfer.Receive'))
    [void](M $filter 'Вставить' @('Событие', $eventNames))
    [void](M $target 'ВыгрузитьЖурналРегистрации' @($events, $filter))
    $found = $false
    foreach ($row in @(Get-Items $events)) {
        $comment = [string](G $row 'Комментарий')
        if ($comment.Contains("Пользователь: $User") -and $comment.Contains($documentName)) { $found = $true }
    }
    Add-Result 'Transfer is recorded in the event log' $found "rows=$(M $events 'Количество')"
}

Invoke-Test 'Register record restored by key' {
    $found = Find-RegisterRecord $source
    $targetKey = @{}
    foreach ($field in $found.Key.Keys) {
        $value = $found.Key[$field]
        if ($value -is [System.__ComObject]) {
            $parts = ([string](M (M $value 'Метаданные') 'ПолноеИмя')).Split('.')
            $collection = @{ 'Справочник' = 'Справочники'; 'Документ' = 'Документы' }[$parts[0]]
            $targetKey[$field] = Get-RefByUuid $target $collection $parts[1] (Get-Uuid $source $value)
        } else { $targetKey[$field] = $value }
    }
    $set = New-Filtered-Set $target $found.Register $targetKey
    S (G $set 'ОбменДанными') 'Загрузка' $true
    [void](M $set 'Записать')
    $keyStructure = M $source 'NewObject' @('Структура')
    foreach ($field in $found.Key.Keys) { [void](M $keyStructure 'Вставить' @($field, $found.Key[$field])) }
    $recordKey = M (G (G $source 'РегистрыСведений') $found.Register) 'СоздатьКлючЗаписи' @(, $keyStructure)
    $recordSelection = New-Selection $source @($recordKey)
    $recordRows = Get-Rows (Invoke-Check $source $recordSelection)
    $openedRecord = M (G $source 'WS_СериализацияСервер') 'ЗначениеПоКлючу' @([string](G $recordRows[0] 'Key'), $recordSelection)
    Add-Result 'Register row opens its record' ($null -ne $openedRecord) "rows=$($recordRows.Count)"
    $transfer = Invoke-Transfer $source $recordSelection
    $sourceSet = New-Filtered-Set $source $found.Register $found.Key
    [void](M $sourceSet 'Прочитать')
    $targetSet = New-Filtered-Set $target $found.Register $targetKey
    [void](M $targetSet 'Прочитать')
    $expected = M $sourceSet 'Количество'
    $actual = M $targetSet 'Количество'
    Add-Result 'Register record restored by key' ((G $transfer 'Записано') -and $actual -eq $expected -and $actual -gt 0) "register=$($found.Register) expected=$expected actual=$actual err=$(G $transfer 'Ошибка')"
}

# --- 1.4.0: записи регистров, связанных с объектом ---

$script:regSet = $null
$section = 'registers'
Invoke-Test 'Alt+P without remembered registers skips them' {
    $script:regSet = Find-ObjectRegisterSet $source 2 500
    if ($null -eq $regSet) { throw 'No catalog item with 2..500 records in a leading register dimension found.' }
    $selection = New-Selection $source @($regSet.Ref)
    $choice = "$($regSet.Register).$($regSet.Dimension)"
    Set-RememberedRegisters $source $regSet.Kind @() @($choice)
    # Объект должен быть на приёмнике: иначе наборы без него не запишутся.
    $prepare = Invoke-Transfer $source $selection
    $rows = Get-RegisterRows (Invoke-Check $source $selection) $regSet.Register $regSet.Dimension
    Add-Result 'Alt+P without remembered registers skips them' ((G $prepare 'Записано') -and $rows.Count -eq 0) "register=$($regSet.Register).$($regSet.Dimension) count=$($regSet.Count) rows=$($rows.Count) err=$(G $prepare 'Ошибка')"
}

Invoke-Test 'Register button shows only differing sets' {
    if ($null -eq $regSet) { throw 'no register set' }
    Clear-TargetSet $regSet
    $selection = New-Selection $source @($regSet.Ref)
    $rows = Get-RegisterRows (Invoke-Check $source $selection $true) $regSet.Register $regSet.Dimension
    $script:regKey = if ($rows.Count -gt 0) { [string](G $rows[0] 'Key') } else { '' }
    $action = if ($rows.Count -gt 0) { G $rows[0] 'Action' } else { '' }
    $remembered = if ($rows.Count -gt 0) { G $rows[0] 'Remembered' } else { $null }
    Add-Result 'Register button shows only differing sets' ($rows.Count -eq 1 -and $action -eq 'create' -and $remembered -eq $false) "rows=$($rows.Count) action=$action remembered=$remembered"
}

Invoke-Test 'Checked set is written with the object' {
    if (-not $regKey) { throw 'no register row' }
    $selection = New-Selection $source @($regSet.Ref)
    $transfer = Invoke-Transfer $source $selection '' $null $false $true (New-Selection $source @($regKey))
    $actual = Get-TargetSetCount $regSet
    Add-Result 'Checked set is written with the object' ((G $transfer 'Записано') -and $actual -eq $regSet.Count) "expected=$($regSet.Count) actual=$actual err=$(G $transfer 'Ошибка')"
    $rows = Get-RegisterRows (Invoke-Check $source $selection $true) $regSet.Register $regSet.Dimension
    Add-Result 'Identical set is not shown' ($rows.Count -eq 0) "rows=$($rows.Count)"
}

Invoke-Test 'Source remembers the transferred register' {
    $choice = "$($regSet.Register).$($regSet.Dimension)"
    $stored = Get-RememberedRegisters $source $regSet.Kind
    Add-Result 'Source remembers the transferred register' ($stored -contains $choice) "stored=$($stored -join ',')"
}

Invoke-Test 'Remembered register is checked without the button' {
    Clear-TargetSet $regSet
    $rows = Get-RegisterRows (Invoke-Check $source (New-Selection $source @($regSet.Ref))) $regSet.Register $regSet.Dimension
    $remembered = if ($rows.Count -gt 0) { G $rows[0] 'Remembered' } else { $null }
    Add-Result 'Remembered register is checked without the button' ($rows.Count -eq 1 -and $remembered -eq $true) "rows=$($rows.Count) remembered=$remembered"
}

Invoke-Test 'Shown unchecked register is forgotten' {
    Clear-TargetSet $regSet
    $choice = "$($regSet.Register).$($regSet.Dimension)"
    $selection = New-Selection $source @($regSet.Ref)
    $transfer = Invoke-Transfer $source $selection '' $null $false $true $null (New-Selection $source @($regKey))
    $stored = Get-RememberedRegisters $source $regSet.Kind
    $targetCount = Get-TargetSetCount $regSet
    Add-Result 'Shown unchecked register is forgotten' ((G $transfer 'Записано') -and $stored -notcontains $choice -and $targetCount -eq 0) "stored=$($stored -join ',') targetRecords=$targetCount err=$(G $transfer 'Ошибка')"
}

Invoke-Test 'Too many records are not read' {
    $big = Find-ObjectRegisterSet $source 501 100000000
    if ($null -eq $big) {
        Add-Result 'Too many records are not read' $true 'no object with more than 500 records: skipped'
        return
    }
    $check = Invoke-Check $source (New-Selection $source @($big.Ref)) $true
    $rows = Get-RegisterRows $check $big.Register $big.Dimension
    $action = if ($rows.Count -gt 0) { G $rows[0] 'Action' } else { '' }
    Add-Result 'Too many records are not read' ($rows.Count -eq 1 -and $action -eq 'toomany') "register=$($big.Register) count=$($big.Count) action=$action err=$(G $check 'Ошибка')"
}

# --- 1.5.0: отличия и выбор по отдельным записям ---

function Get-ObjectSet($v, $found, $ref) {
    $set = M (G (G $v 'РегистрыСведений') $found.Register) 'СоздатьНаборЗаписей'
    [void](M (G (G $set 'Отбор') $found.Dimension) 'Установить' @(, $ref))
    [void](M $set 'Прочитать')
    S (G $set 'ОбменДанными') 'Загрузка' $true
    , $set
}

function New-RowChoice([string] $key, [string[]] $ids) {
    $choice = M $source 'NewObject' @('Соответствие')
    [void](M $choice 'Вставить' @($key, (New-Selection $source $ids)))
    , $choice
}

function Get-RowDiffs($row) {
    @(Get-Items (G $row 'RowDiffs') | ForEach-Object { [pscustomobject]@{ Id = [string](G $_ 'Id'); Status = [string](G $_ 'Status'); Changes = [string](G $_ 'Changes'); Text = [string](G $_ 'Presentation') } })
}

$script:rowSet = $null
Invoke-Test 'Row differences are listed' {
    $script:rowSet = Find-ObjectRegisterSet $source 3 500 $true
    if ($null -eq $rowSet) { throw 'No catalog item with 3..500 records and a number or boolean field found.' }
    $script:rowSelection = New-Selection $source @($rowSet.Ref)
    $script:rowTargetRef = Get-RefByUuid $target 'Справочники' $rowSet.Catalog (Get-Uuid $source $rowSet.Ref)
    # Сначала приёмник делается равным источнику, затем вносятся три отличия.
    $equal = Invoke-Transfer $source $rowSelection
    Clear-TargetSet $rowSet
    $rows = Get-RegisterRows (Invoke-Check $source $rowSelection $true) $rowSet.Register $rowSet.Dimension
    $script:rowKey = [string](G $rows[0] 'Key')
    [void](Invoke-Transfer $source $rowSelection '' $null $false $true (New-Selection $source @($rowKey)))
    $copied = Get-TargetSetCount $rowSet

    $targetSet = Get-ObjectSet $target $rowSet $rowTargetRef
    $record = M $targetSet 'Получить' @(1)
    $old = G $record $rowSet.Field
    if ($old -is [bool]) { S $record $rowSet.Field (-not $old) } else { S $record $rowSet.Field $(if ($old -eq 1) { 2 } else { 1 }) }
    [void](M $targetSet 'Удалить' @(0))
    [void](M $targetSet 'Записать')
    $sourceSet = Get-ObjectSet $source $rowSet $rowSet.Ref
    $script:rowSaved = M $sourceSet 'Выгрузить'
    [void](M $sourceSet 'Удалить' @(2))
    [void](M $sourceSet 'Записать')

    $row = (Get-RegisterRows (Invoke-Check $source $rowSelection $true) $rowSet.Register $rowSet.Dimension)[0]
    $script:diffs = @(Get-RowDiffs $row)
    $statuses = ($diffs | ForEach-Object Status) -join ','
    $selected = @(Get-Items (G $row 'RowsSelected'))
    $deleteId = ($diffs | Where-Object Status -eq 'delete').Id
    $arrow = ($diffs | Where-Object Status -eq 'change').Changes
    $ok = $copied -eq $rowSet.Count -and $statuses -eq 'change,add,delete' -and $selected.Count -eq 2 -and $selected -notcontains $deleteId -and
        $arrow -match ' → ' -and (G $row 'RowsSelectable') -and (G $row 'RowsDeleted') -eq 0
    Add-Result 'Row differences are listed' $ok "register=$($rowSet.Register).$($rowSet.Dimension) copied=$copied/$($rowSet.Count) statuses=$statuses selected=$($selected.Count) text='$(G $row 'RowsText')' change='$arrow' err=$(G $equal 'Ошибка')"
}

Invoke-Test 'Only the chosen record is written' {
    $add = ($diffs | Where-Object Status -eq 'add').Id
    $transfer = Invoke-Transfer $source $rowSelection '' $null $false $true (New-Selection $source @($rowKey)) $null (New-RowChoice $rowKey @($add))
    $row = (Get-RegisterRows (Invoke-Check $source $rowSelection $true) $rowSet.Register $rowSet.Dimension)[0]
    $left = (Get-RowDiffs $row | ForEach-Object Status) -join ','
    $actual = Get-TargetSetCount $rowSet
    Add-Result 'Only the chosen record is written' ((G $transfer 'Записано') -and $left -eq 'change,delete' -and $actual -eq $rowSet.Count) "left=$left target=$actual err=$(G $transfer 'Ошибка')"
}

Invoke-Test 'Target-only record is kept by default' {
    $transfer = Invoke-Transfer $source $rowSelection '' $null $false $true (New-Selection $source @($rowKey))
    $row = (Get-RegisterRows (Invoke-Check $source $rowSelection $true) $rowSet.Register $rowSet.Dimension)[0]
    $left = (Get-RowDiffs $row | ForEach-Object Status) -join ','
    $actual = Get-TargetSetCount $rowSet
    Add-Result 'Target-only record is kept by default' ((G $transfer 'Записано') -and $left -eq 'delete' -and $actual -eq $rowSet.Count) "left=$left target=$actual text='$(G $row 'RowsText')' err=$(G $transfer 'Ошибка')"
    $serialization = G $source 'WS_СериализацияСервер'
    $ownerKey = [string](M $serialization 'КлючСсылки' @(, (M $serialization 'ОписаниеСсылки' @(, $rowSet.Ref))))
    # Сам объект снят галочкой: набор без отмеченных записей не отправляется сам по себе.
    $none = Invoke-Transfer $source $rowSelection '' (New-Selection $source @($ownerKey)) $false $true (New-Selection $source @($rowKey))
    Add-Result 'Set without chosen records is not sent' (-not (G $none 'Записано') -and (G $none 'КодОшибки') -eq 'WS_NOTHING_SELECTED') "code=$(G $none 'КодОшибки')"
}

Invoke-Test 'Target-only record is deleted when chosen' {
    $delete = ($diffs | Where-Object Status -eq 'delete').Id
    $choice = New-RowChoice $rowKey @($delete)
    $row = (Get-RegisterRows (Invoke-Check $source $rowSelection $true $choice) $rowSet.Register $rowSet.Dimension)[0]
    $deleted = G $row 'RowsDeleted'
    $transfer = Invoke-Transfer $source $rowSelection '' $null $false $true (New-Selection $source @($rowKey)) $null $choice
    $rows = Get-RegisterRows (Invoke-Check $source $rowSelection $true) $rowSet.Register $rowSet.Dimension
    $actual = Get-TargetSetCount $rowSet
    Add-Result 'Target-only record is deleted when chosen' ((G $transfer 'Записано') -and $deleted -eq 1 -and $rows.Count -eq 0 -and $actual -eq ($rowSet.Count - 1)) "announced=$deleted target=$actual rows=$($rows.Count) err=$(G $transfer 'Ошибка')"
}

if ($null -ne $rowSaved) {
    $restore = Get-ObjectSet $source $rowSet $rowSet.Ref
    [void](M $restore 'Загрузить' @(, $rowSaved))
    [void](M $restore 'Записать')
    [void](Invoke-Transfer $source $rowSelection '' $null $false $true (New-Selection $source @($rowKey)))
    $rows = Get-RegisterRows (Invoke-Check $source $rowSelection $true) $rowSet.Register $rowSet.Dimension
    Add-Result 'Bases are equal after restore' ($rows.Count -eq 0 -and (Get-TargetSetCount $rowSet) -eq $rowSet.Count) "rows=$($rows.Count)"
    Set-RememberedRegisters $source $rowSet.Kind @() @("$($rowSet.Register).$($rowSet.Dimension)")
}

# Набор документа переносится целиком: по одной записи выбрать нельзя, но отличия видны.
Invoke-Test 'Recorder set shows differences and is replaced whole' {
    $done = $false
    foreach ($register in @(Get-Items (G (G $source 'Метаданные') 'РегистрыСведений'))) {
        $name = G $register 'Имя'
        $data = M (M $source 'NewObject' @('Запрос', "ВЫБРАТЬ ПЕРВЫЕ 1 * ИЗ РегистрСведений.$name")) 'Выполнить'
        if ($null -eq (M (G $data 'Колонки') 'Найти' @('Регистратор'))) { continue }
        $line = M $data 'Выбрать'
        if (-not (M $line 'Следующий')) { continue }
        $recorder = G $line 'Регистратор'
        $document = ([string](M (M $recorder 'Метаданные') 'ПолноеИмя')).Split('.')[1]
        $targetRecorder = Get-RefByUuid $target 'Документы' $document (Get-Uuid $source $recorder)
        # Запрос вместо ПолучитьОбъект: подписки конфигурации могут не работать во внешнем соединении.
        $exists = M $target 'NewObject' @('Запрос', "ВЫБРАТЬ ПЕРВЫЕ 1 ИСТИНА КАК Найден ИЗ Документ.$document КАК Т ГДЕ Т.Ссылка = &Ссылка")
        [void](M $exists 'УстановитьПараметр' @('Ссылка', $targetRecorder))
        if (M (M $exists 'Выполнить') 'Пустой') { continue }
        $key = $null
        foreach ($fields in @(@('Регистратор', 'НомерСтроки'), @('Период', 'Регистратор', 'НомерСтроки'))) {
            try {
                $structure = M $source 'NewObject' @('Структура')
                foreach ($field in $fields) { [void](M $structure 'Вставить' @($field, (G $line $field))) }
                $key = M (G (G $source 'РегистрыСведений') $name) 'СоздатьКлючЗаписи' @(, $structure)
                if ((Get-Uuid $source (G $key 'Регистратор')) -eq (Get-Uuid $source $recorder)) { break } else { $key = $null }
            } catch { $key = $null }
        }
        if ($null -eq $key) { continue }
        $selection = New-Selection $source @($key)
        [void](Invoke-Transfer $source $selection)
        $set = M (G (G $target 'РегистрыСведений') $name) 'СоздатьНаборЗаписей'
        [void](M (G (G $set 'Отбор') 'Регистратор') 'Установить' @(, $targetRecorder))
        [void](M $set 'Прочитать')
        $expected = M $set 'Количество'
        if ($expected -eq 0) { continue }
        [void](M $set 'Удалить' @(($expected - 1)))
        S (G $set 'ОбменДанными') 'Загрузка' $true
        [void](M $set 'Записать')
        $row = (Get-Rows (Invoke-Check $source $selection))[0]
        $statuses = (Get-RowDiffs $row | ForEach-Object Status) -join ','
        $transfer = Invoke-Transfer $source $selection
        [void](M $set 'Прочитать')
        $actual = M $set 'Количество'
        Add-Result 'Recorder set shows differences and is replaced whole' ($statuses -eq 'add' -and -not (G $row 'RowsSelectable') -and (G $transfer 'Записано') -and $actual -eq $expected) "register=$name statuses=$statuses text='$(G $row 'RowsText')' expected=$expected actual=$actual err=$(G $transfer 'Ошибка')"
        $done = $true
        break
    }
    if (-not $done) { Add-Result 'Recorder set shows differences and is replaced whole' $true 'no recorder register with records: skipped' }
}

# Источники до 1.5.0 поля RowDetails и SelectedRows не присылают: ответ и запись для них прежние.
Invoke-Test 'Older source gets the previous behaviour' {
    $serialization = G $source 'WS_СериализацияСервер'
    $receiverSerialization = G $target 'WS_СериализацияСервер'
    $types = M $serialization 'ТипыСсылокПереноса'
    $meta = M (G (G $source 'Метаданные') 'РегистрыСведений') 'Найти' @($rowSet.Register)
    # Лишняя запись на приёмнике должна исчезнуть: старый источник заменяет набор целиком.
    $sourceSet = Get-ObjectSet $source $rowSet $rowSet.Ref
    $saved = M $sourceSet 'Выгрузить'
    [void](M $sourceSet 'Удалить' @(0))
    [void](M $sourceSet 'Записать')
    try {
        $item = M $serialization 'СоздатьЭлементНабораПоИзмерению' @($rowSet.Ref, $meta, $rowSet.Dimension, $types)
        $plainItem = @{ Related = $false; Movements = @(); Refs = @(); MovementRefs = @() }
        foreach ($field in 'Kind', 'Name', 'Type', 'Uuid', 'Presentation', 'Payload') { $plainItem[$field] = [string](G $item $field) }
        $body = @{ Items = @($plainItem); AllowedMissing = @() } | ConvertTo-Json -Compress -Depth 5
        $targetUser = M (G $target 'ПользователиИнформационнойБазы') 'НайтиПоИмени' @($User)
        $targetId = [string](M (G $target 'WS_ОкружениеСервер') 'ПолучитьИдентификатор')
        $answers = @{}
        foreach ($operation in 'check', 'apply') {
            $time = [string](M $target 'XMLСтрока' @(, (M $target 'ТекущаяДатаСеанса')))
            $signature = [string](M $receiverSerialization 'ПодписьЗапроса' @([string](G $targetUser 'СохраняемоеЗначениеПароля'), $operation, $User, $targetId, $time, $body))
            $request = @{ ProtocolVersion = 3; User = $User; Source = 'hkt-test'; Target = $targetId; Time = $time; Reason = 'HKT'; Signature = $signature; Body = $body } | ConvertTo-Json -Compress
            $method = if ($operation -eq 'check') { 'ПроверитьПакет' } else { 'ПрименитьПакет' }
            $answers[$operation] = [string](M (G $target 'WS_ПриёмникСервер') $method @($request))
        }
        $actual = Get-TargetSetCount $rowSet
    } finally {
        [void](M $sourceSet 'Загрузить' @(, $saved))
        [void](M $sourceSet 'Записать')
        [void](Invoke-Transfer $source $rowSelection '' $null $false $true (New-Selection $source @($rowKey)))
        Set-RememberedRegisters $source $rowSet.Kind @() @("$($rowSet.Register).$($rowSet.Dimension)")
    }
    $check = $answers['check'] | ConvertFrom-Json
    $apply = $answers['apply'] | ConvertFrom-Json
    Add-Result 'Older source gets the previous behaviour' ($check.Ok -and -not ($check.Items[0].PSObject.Properties.Name -contains 'Rows') -and $apply.Ok -and $actual -eq ($rowSet.Count - 1)) "check=$($check.Ok) action=$($check.Items[0].Action) apply=$($apply.Ok) $($apply.Error) target=$actual/$($rowSet.Count)"
}

# Источник отправляет RememberRegisters только рабочей базе, а тестовые базы — копии.
# Поэтому приём поля проверяется подписанным запросом напрямую.
Invoke-Test 'Target keeps RememberRegisters' {
    $kind = 'Справочник.HKT_Test'
    $choice = 'HKT_Register.HKT_Dimension'
    $serialization = G $target 'WS_СериализацияСервер'
    $targetUser = M (G $target 'ПользователиИнформационнойБазы') 'НайтиПоИмени' @($User)
    $hash = [string](G $targetUser 'СохраняемоеЗначениеПароля')
    $targetId = [string](M (G $target 'WS_ОкружениеСервер') 'ПолучитьИдентификатор')
    $time = [string](M $target 'XMLСтрока' @(, (M $target 'ТекущаяДатаСеанса')))
    $body = @{ Items = @(); AllowedMissing = @(); RememberRegisters = @(@{ Object = $kind; Checked = @($choice); Unchecked = @() }) } | ConvertTo-Json -Compress -Depth 5
    $signature = [string](M $serialization 'ПодписьЗапроса' @($hash, 'apply', $User, $targetId, $time, $body))
    $request = @{ ProtocolVersion = 3; User = $User; Source = 'hkt-test'; Target = $targetId; Time = $time; Reason = 'HKT'; Signature = $signature; Body = $body } | ConvertTo-Json -Compress
    $answer = M $serialization 'СообщениеИзJSON' @([string](M (G $target 'WS_ПриёмникСервер') 'ПрименитьПакет' @($request)))
    $stored = Get-RememberedRegisters $target $kind
    Set-RememberedRegisters $target $kind @() @($choice)
    $cleared = Get-RememberedRegisters $target $kind
    Add-Result 'Target keeps RememberRegisters' ((G $answer 'Ok') -and $stored -contains $choice -and $cleared.Count -eq 0) "ok=$(G $answer 'Ok') code=$(G $answer 'Code') stored=$($stored -join ',')"
}

$section = 'setup'
Invoke-Test 'Same base is blocked' {
    if ($null -eq $linked) { $script:linked = New-LinkedCatalogItems $source }
    [void](M (G $source 'WS_ОкружениеСервер') 'ВключитьПриём')
    $selection = New-Selection $source @($linked.Child)
    $sameUrl = $TargetUrl.Replace($TargetRef, $SourceRef)
    $check = M (G $source 'WS_ТранспортСервер') 'Проверить' @($selection, $sameUrl, '')
    $code = G $check 'КодОшибки'
    Add-Result 'Same base is blocked' ($code -eq 'WS_SAME_ENVIRONMENT') "code=$code err=$(G $check 'Ошибка')"
}

function New-ForgedRequest($v, [string] $signature, [string] $time, [string] $targetId, [string] $userName) {
    $id = if ($targetId) { $targetId } else { [string](M (G $v 'WS_ОкружениеСервер') 'ПолучитьИдентификатор') }
    @{ ProtocolVersion = 3; User = $userName; Source = 'forged'; Target = $id; Time = $time; Reason = ''; Signature = $signature; Body = '{"Items":[],"AllowedMissing":[]}' } | ConvertTo-Json -Compress
}

$now = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')

$section = 'security'
Invoke-Test 'Forged signature is rejected' {
    $request = New-ForgedRequest $target 'forged-signature' $now '' $User
    $answer = M (G $target 'WS_СериализацияСервер') 'СообщениеИзJSON' @([string](M (G $target 'WS_ПриёмникСервер') 'ПрименитьПакет' @($request)))
    $code = G $answer 'Code'
    Add-Result 'Forged signature is rejected' ($code -eq 'WS_ACCESS_DENIED') "code=$code"
}

Invoke-Test 'Unknown user is rejected' {
    $request = New-ForgedRequest $target 'forged-signature' $now '' 'no_such_user_hkt'
    $answer = M (G $target 'WS_СериализацияСервер') 'СообщениеИзJSON' @([string](M (G $target 'WS_ПриёмникСервер') 'ПрименитьПакет' @($request)))
    $code = G $answer 'Code'
    Add-Result 'Unknown user is rejected' ($code -eq 'WS_ACCESS_DENIED') "code=$code"
}

Invoke-Test 'Expired request is rejected' {
    $request = New-ForgedRequest $target 'forged-signature' '2000-01-01T00:00:00' '' $User
    $answer = M (G $target 'WS_СериализацияСервер') 'СообщениеИзJSON' @([string](M (G $target 'WS_ПриёмникСервер') 'ПрименитьПакет' @($request)))
    $code = G $answer 'Code'
    Add-Result 'Expired request is rejected' ($code -eq 'WS_REQUEST_EXPIRED') "code=$code"
}

Invoke-Test 'Request for another base is rejected' {
    $request = New-ForgedRequest $target 'forged-signature' $now 'another/base' $User
    $answer = M (G $target 'WS_СериализацияСервер') 'СообщениеИзJSON' @([string](M (G $target 'WS_ПриёмникСервер') 'ПрименитьПакет' @($request)))
    $code = G $answer 'Code'
    Add-Result 'Request for another base is rejected' ($code -eq 'WS_TARGET_MISMATCH') "code=$code"
}

Invoke-Test 'Service account cannot open the base' {
    $gateUser = [string](M (G $target 'WS_ОкружениеСервер') 'ИмяСлужебногоПользователя')
    $gatePassword = [string](M (G $target 'WS_ОкружениеСервер') 'ПарольСлужебногоПользователя')
    try {
        $gate = $connector.Connect("Srvr=`"$Server`";Ref=`"$TargetRef`";Usr=`"$gateUser`";Pwd=`"$gatePassword`"")
        Add-Result 'Service account cannot open the base' $false 'external connection was allowed'
    } catch {
        Add-Result 'Service account cannot open the base' $true 'external connection refused'
    }
}

$results | Format-Table -AutoSize -Wrap
if ($results.Passed -contains $false) { exit 1 }
