# --------------------------------------------------
# Microsoft Graph PowerShell を使用する例 (推奨)
# --------------------------------------------------

Import-Module Microsoft.Graph.Authentication
Import-Module Microsoft.Graph.Users # Get-MgUserCalendarView など
Import-Module Microsoft.Graph.Users.Actions # Find-MgUserMeetingTime など
Import-Module Microsoft.Graph.Calendar

function Find-AvailableRoom {
    param (
        [DateTime]$StartTime,
        [DateTime]$EndTime,
        [string[]]$RoomsToCheck
    )

    foreach ($roomEmail in $RoomsToCheck) {
        Write-Host "  - $roomEmail の空き状況を直接確認中..."

        try {
            # Get-MgUserCalendarView を会議室のメールアドレスに対して実行
            $roomCalendarEvents = Get-MgUserCalendarView -UserId $roomEmail `
                                                        -StartDateTime $StartTime.ToUniversalTime().ToString("o") `
                                                        -EndDateTime $EndTime.ToUniversalTime().ToString("o") `
                                                        -ErrorAction Stop # ★★★ エラー発生時に処理を停止させる

            # 指定した時間内に予定がなければ、空いていると判断
            if ($roomCalendarEvents.Count -eq 0) {
                Write-Host "  - $roomEmail が利用可能です。" -ForegroundColor Green
                return $roomEmail
            } else {
                # デバッグ用に、もし予定があればその件名を表示
                Write-Host "  - $roomEmail は以下の予定があるため利用できません:"
                foreach($evt in $roomCalendarEvents){
                    Write-Host "    - $($evt.Subject)"
                }
            }
        } catch {
            # アクセス権限がない場合などにエラーが発生する可能性がある
            Write-Warning "  - $roomEmail の予定表確認中にエラーが発生しました: $($_.Exception.Message)"
        }
    }

    Write-Host "  - 利用可能な会議室は見つかりませんでした。" -ForegroundColor Red
    return $null
}

function Update-EventWithNewRoom {
    param (
        $OriginalEvent,
        [string]$NewRoomEmail
    )

    Write-Host "  - 既存の予定を新しい会議室 ($NewRoomEmail) で更新します..."

    # 元の出席者リストから辞退した会議室を除外し、新しい会議室を追加
    $newAttendees = @()
    foreach ($attendee in $OriginalEvent.Attendees) {
        # 辞退したリソースは除外
        if ($attendee.Type -eq 'Resource' -and $attendee.Status.Response -eq 'Declined') {
            continue
        }
        # 新しい会議室は後で追加するので、既存のリソースも除外
        if ($attendee.Type -eq 'Resource') {
            continue
        }
        $newAttendees += @{
            Type = $attendee.Type
            EmailAddress = @{ Address = $attendee.EmailAddress.Address; Name = $attendee.EmailAddress.Name }
        }
    }
    # 新しい会議室を追加
    $newAttendees += @{
        Type = "Resource"
        EmailAddress = @{ Address = $NewRoomEmail; Name = $NewRoomEmail } # Nameは適宜調整
    }

    $eventBody = @{
        Attendees = $newAttendees
        Location = @{
            DisplayName = $NewRoomEmail # 新しい会議室名を設定
            LocationEmailAddress = $NewRoomEmail
        }
    }

    try {
        # Update-MgUserEvent を使用して既存のイベントを更新
        $updatedEvent = Update-MgUserEvent -UserId $currentUserUpn -EventId $OriginalEvent.Id -BodyParameter $eventBody
        Write-Host "  - 予定を更新しました: $($updatedEvent.Subject) (ID: $($updatedEvent.Id))" -ForegroundColor Green
        return $updatedEvent
    } catch {
        Write-Error "  - 予定の更新に失敗しました: $($_.Exception.Message)"
        return $null
    }
}

# 1. Microsoft Graph への接続
# 予定表の読み取りに必要なスコープ (権限) を指定
$scopes = @("Calendars.Read", "Calendars.ReadWrite")

try {
    Connect-MgGraph -Scopes $scopes -NoWelcome
    Write-Host "Microsoft Graph に接続しました。" -ForegroundColor Green
} catch {
    Write-Error "Microsoft Graph への接続に失敗しました: $_"
    return
}

# 2. 期間の設定
$startDate = (Get-Date).Date
$endDate = $startDate.AddDays(7)

# 3. チェック対象のユーザーのIDを取得
# デフォルトは接続ユーザー自身
try {
    # Get-MgContext からサインイン中のユーザーのUPN (メールアドレス) を取得
    $currentUserUpn = (Get-MgContext).Account
    if ([string]::IsNullOrEmpty($currentUserUpn)) {
        throw "サインイン中のユーザーのUPNが取得できませんでした。"
    }
    # UPN を使って、対象のユーザー情報を正確に取得し、そのIDを使用する
    $targetUserId = (Get-MgUser -UserId $currentUserUpn).Id
    Write-Host "ユーザー ($currentUserUpn) の予定表をチェックします。"
} catch {
    Write-Error "サインインしているユーザーのID取得に失敗しました。$_"
    Disconnect-MgGraph
    return
}

# ★★★ 追加: UserIdが取得できたかチェック ★★★
if ([string]::IsNullOrEmpty($targetUserId)) {
    Write-Error "ユーザーIDが取得できませんでした。Microsoft Graphへの接続状態を確認してください。"
    Disconnect-MgGraph
    return
}

# 他のユーザーを対象にする場合 (UserPrincipalName または ID)
# (対象ユーザーの予定表を読み取る権限 (Calendars.Read.Shared など) が別途必要になる場合があります)
# $targetUserId = "user@example.com"

# 4. 予定の取得 (CalendarView を使用)
Write-Host "[$(($startDate).ToString('yyyy/MM/dd HH:mm:ss')) - $(($endDate).ToString('yyyy/MM/dd HH:mm:ss'))] の予定を取得中..."
try {
    # Get-MgUserCalendarView は日付をISO 8601形式の文字列で渡します
    $calendarEvents = Get-MgUserCalendarView -UserId $targetUserId `
                                            -StartDateTime $startDate.ToString("o") `
                                            -EndDateTime $endDate.ToString("o") `
                                            -Top 100 # 必要に応じて件数を調整
} catch {
    Write-Error "予定の取得に失敗しました: $_"
    Disconnect-MgGraph
    return
}

Write-Host "$($calendarEvents.Count) 件の予定が見つかりました。"

# 5. 各予定をチェックし、辞退された会議室があれば通知する
$declinedCount = 0
Write-Host "--------------------------------------------------"
Write-Host "辞退された会議室がないかチェックします..."

foreach ($event in $calendarEvents) {
    # $event.Attendees から Type が 'Resource' かつ 状態が 'Declined' のものをフィルタリング
    $declinedResources = $event.Attendees | Where-Object { $_.Type -eq 'Resource' -and $_.Status.Response -eq 'Declined' }
    
    # "辞退" した会議室があった場合のみ表示
    if ($declinedResources) {
        $declinedCount++
        Write-Host "--------------------------------------------------" -ForegroundColor Yellow
        Write-Host "【要確認】以下の予定で辞退された会議室があります" -ForegroundColor Yellow
        Write-Host "予定: $($event.Subject)"
        # Graph API が返す日時はUTCの場合があるため、ローカル時刻に変換 (オプション)
        $startTime = [System.TimeZoneInfo]::ConvertTimeFromUtc($event.Start.DateTime, [System.TimeZoneInfo]::FindSystemTimeZoneById('Tokyo Standard Time'))
        $endTime = [System.TimeZoneInfo]::ConvertTimeFromUtc($event.End.DateTime, [System.TimeZoneInfo]::FindSystemTimeZoneById('Tokyo Standard Time'))
        Write-Host "日時: $($startTime.ToString('yyyy/MM/dd HH:mm:ss')) - $($endTime.ToString('yyyy/MM/dd HH:mm:ss'))"
        
        foreach ($resource in $declinedResources) {
            $resourceName = $resource.EmailAddress.Name
            $resourceEmail = $resource.EmailAddress.Address

            Write-Host "  [辞退した会議室]: $resourceName ($resourceEmail)" -ForegroundColor Red

            # ★★★ ここから再予約ロジックを追加 ★★★
            Write-Host "  - 辞退された会議室 ($resourceEmail) の空き状況を再確認中..."

            # イベントの期間をTimeSpanで計算
            $duration = New-TimeSpan -Start $event.Start.DateTime -End $event.End.DateTime

            $findRoomParams = @{
                StartTime = $event.Start.DateTime
                EndTime = $event.End.DateTime
                RoomsToCheck = @($resourceEmail)
            }
            $newRoomEmail = Find-AvailableRoom @findRoomParams

            if ($newRoomEmail) {
                Write-Host "  - 辞退された会議室の代わりに ($newRoomEmail) が利用可能です。予定を更新します。"
                $updatedEvent = Update-EventWithNewRoom -OriginalEvent $event -NewRoomEmail $newRoomEmail

                if ($updatedEvent) {
                    Write-Host "  - 予定の更新が成功しました。" -ForegroundColor Green
                } else {
                    Write-Error "  - 予定の更新に失敗しました。"
                }
            } else {
                Write-Host "  - 辞退された会議室 ($resourceEmail) はまだ利用できません。手動で調整してください。" -ForegroundColor Yellow
            }
            # ★★★ 再予約ロジックここまで ★★★
        }
    }
}

# 最終結果のサマリー
if ($declinedCount -eq 0) {
    Write-Host "期間内に辞退された会議室はありませんでした。" -ForegroundColor Green
} else {
    Write-Host "--------------------------------------------------" -ForegroundColor Yellow
    Write-Host "合計 $declinedCount 件の予定で辞退された会議室が見つかりました。" -ForegroundColor Yellow
}

# 6. 接続の切断
Write-Host "--------------------------------------------------"
Write-Host "Microsoft Graph から切断します。"
Disconnect-MgGraph | Out-Null