# ============================================================
# Azure Automation용 메일 삭제 스크립트
# 기능: 특정 사용자 사서함에서 지정된 도메인과의 메일 중
#       일정 기간 이전의 메일을 모든 폴더(하위폴더 포함)에서 삭제
# 삭제 조건: 메일 참여자(발신자+수신자)가 MyDomain과 PartnerDomain으로만
#            구성되어 있고, PartnerDomain 참여자가 1명 이상 존재할 때만 삭제
#            (제3의 외부 도메인이 포함된 메일은 삭제하지 않음)
# ============================================================

# --- 파라미터 정의 ---
# Runbook 실행 시 Azure Portal에서 입력받는 값들
param(
    # 삭제 대상 사용자 이메일 주소 (여러 명일 경우 쉼표로 구분)
    # 예: "userA@domain01.com, userB@domain01.com"
    [string]$TargetUsersInput = "user1@domain01.com, user2@domain01.com",

    # 대상 사용자들이 속한 도메인
    # 삭제 판정 시 이 도메인의 참여자는 "내부"로 간주하여 무시함
    [string]$MyDomain = "domain01.com",

    # 삭제할 메일의 상대 도메인 (여러 개일 경우 쉼표로 구분)
    # 이 도메인의 참여자가 포함된 메일이 삭제 대상이 됨
    # 단, 제3의 외부 도메인 참여자가 있으면 삭제하지 않음
    [string]$PartnerDomain = "domain01csg.com, aaa.com",

    # 메일 보존 기간 (일 단위)
    # 이 값보다 오래된 메일이 삭제됨 (예: 90 = 90일 이전 메일 삭제)
    [int]$RetentionDays = 90,

    # 테스트 모드 스위치
    # $true  = 실제 삭제하지 않고 대상만 확인 (안전한 테스트용)
    # $false = 실제로 메일을 삭제함 (운영용)
    [bool]$DryRun = $false
)

# --- 파라미터 전처리 ---

# 쉼표로 구분된 사용자 문자열을 개별 배열로 변환
# "user1@domain01.com, user2@domain01.com" → @("user1@domain01.com", "user2@domain01.com")
$targetUsers = $TargetUsersInput -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }

# 쉼표로 구분된 도메인 문자열을 개별 배열로 변환
# "domain01csg.com, aaa.com" → @("domain01csg.com", "aaa.com")
$partnerDomains = $PartnerDomain -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }

# 삭제 기준 날짜 계산
# 현재 시간에서 RetentionDays만큼 빼서 UTC 형식 문자열로 변환
# 예: RetentionDays=90이면 → 90일 전 날짜가 기준이 되어, 그보다 오래된 메일이 삭제됨
$cutoffDate = (Get-Date).AddDays(-$RetentionDays).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")

# --- 인증 ---

# Azure Automation의 시스템 할당 Managed Identity로 Azure에 로그인
# Managed Identity를 사용하면 비밀번호/인증서 없이 안전하게 인증 가능
Connect-AzAccount -Identity | Out-Null

# Microsoft Graph API 호출에 필요한 액세스 토큰 취득
$token = (Get-AzAccessToken -ResourceUrl "https://graph.microsoft.com").Token

# Graph API 요청 시 사용할 HTTP 헤더 구성
# Authorization: 인증 토큰 포함
# Content-Type: JSON 형식 지정
$headers = @{
    "Authorization" = "Bearer $token"
    "Content-Type"  = "application/json"
}

# ============================================================
# 함수: Get-AllMailFolders
# 목적: 지정된 사용자의 모든 메일 폴더를 하위폴더까지 재귀적으로 조회
#
# 배경: Graph API의 /mailFolders 엔드포인트는 최상위 폴더만 반환함
#       Inbox 아래의 하위폴더(하위폴더1, 하위폴더2 등)와
#       중첩된 하위폴더(하위폴더3-1, 3-2 등)는 별도로 조회해야 함
#       이를 위해 /childFolders 엔드포인트를 재귀적으로 호출
# ============================================================
function Get-AllMailFolders {
    param (
        [string]$UserId,                 # 조회할 사용자의 이메일 또는 ID
        [string]$ParentFolderId = $null, # 상위 폴더 ID (null이면 최상위부터 시작)
        [hashtable]$Headers              # API 인증 헤더
    )

    # 수집된 폴더를 저장할 빈 배열 초기화
    $folders = @()

    # API 호출 URL 결정
    if ($ParentFolderId) {
        # 상위 폴더 ID가 있으면 → 해당 폴더의 하위폴더를 조회
        # /mailFolders/{폴더ID}/childFolders 엔드포인트 사용
        $url = "https://graph.microsoft.com/v1.0/users/$UserId/mailFolders/$ParentFolderId/childFolders?`$top=100"
    } else {
        # 상위 폴더 ID가 없으면 → 최상위 폴더 목록을 조회
        # /mailFolders 엔드포인트 사용 (Inbox, Sent Items 등 루트 폴더)
        $url = "https://graph.microsoft.com/v1.0/users/$UserId/mailFolders?`$top=100"
    }

    # 페이징 처리: Graph API는 한 번에 최대 $top개의 결과만 반환
    # 결과가 더 있으면 @odata.nextLink에 다음 페이지 URL이 포함됨
    do {
        try {
            # Graph API 호출하여 폴더 목록 가져오기
            $response = Invoke-RestMethod -Method GET -Uri $url -Headers $Headers

            # 반환된 각 폴더를 순회
            foreach ($folder in $response.value) {
                # 현재 폴더를 결과 배열에 추가
                $folders += $folder

                # 현재 폴더에 하위폴더가 있는지 확인 (childFolderCount > 0)
                # 있으면 이 함수를 재귀 호출하여 하위폴더도 수집
                # 이 재귀 호출이 핵심: Inbox > 하위폴더3 > 하위폴더3-1 같은 깊은 구조도 탐색
                if ($folder.childFolderCount -gt 0) {
                    $folders += Get-AllMailFolders -UserId $UserId -ParentFolderId $folder.id -Headers $Headers
                }
            }

            # 다음 페이지 URL이 있으면 계속, 없으면 $null이 되어 루프 종료
            $url = $response.'@odata.nextLink'
        } catch {
            # API 호출 실패 시 루프 종료 (네트워크 오류, 권한 부족 등)
            $url = $null
        }
    } while ($url)

    # 수집된 모든 폴더(하위폴더 포함) 반환
    return $folders
}

# ============================================================
# 함수: Remove-OldPartnerEmails
# 목적: 특정 폴더에서 조건에 맞는 메일을 삭제
#
# 삭제 조건 (기존 스크립트의 "순수 판정" 로직 적용):
#   1. 메일의 모든 참여자(발신자 + To + CC + BCC)를 수집
#   2. 각 참여자의 도메인을 확인:
#      - MyDomain(@domain01.com) → 내부 사용자로 간주, 무시
#      - PartnerDomain(@domain01csg.com, @aaa.com) → 파트너로 기록
#      - 그 외 도메인 → 제3자로 판정, 즉시 삭제 대상에서 제외
#   3. 파트너가 1명 이상 있고, 제3자가 0명일 때만 삭제
#
# 이렇게 하면 MyDomain과 PartnerDomain 사이의 순수 내부 메일만 삭제되고,
# 외부 제3자가 포함된 메일은 보존됨
# ============================================================
function Remove-OldPartnerEmails {
    param (
        [string]$UserId,        # 대상 사용자의 이메일 또는 ID
        [string]$FolderId,      # 삭제 대상 폴더의 ID
        [string]$CutoffDate,    # 삭제 기준 날짜 (이 날짜보다 이전에 받은 메일이 삭제됨)
        [array]$PartnerDomains, # 삭제 대상 발신 도메인 배열 (예: @("domain01csg.com", "aaa.com"))
        [string]$MyDomain,      # 내부 도메인 (이 도메인 참여자는 판정에서 무시)
        [string]$TargetUPN,     # 현재 처리 중인 사용자의 UPN (판정에서 내부로 간주)
        [hashtable]$Headers,    # API 인증 헤더
        [bool]$DryRun           # $true이면 삭제하지 않고 조회만 수행
    )

    # OData $filter로 기준일 이전 메일만 조회하는 조건 생성
    # receivedDateTime lt 2026-01-15T00:00:00Z → 해당 날짜 이전에 받은 메일
    $filterQuery = "receivedDateTime lt $CutoffDate"

    # $filter 값을 URL 안전하게 인코딩
    # 날짜 문자열의 콜론(:), 플러스(+) 등 특수문자가 URL에서 깨지는 것을 방지
    $encodedFilter = [uri]::EscapeDataString($filterQuery)

    # Graph API 메일 조회 URL 구성
    # $filter: 기준일 이전 메일만 (인코딩 적용)
    # $select: 필요한 필드만 선택 → 성능 최적화
    #   - id: 삭제 시 메일 식별용
    #   - subject: DryRun 로그용
    #   - from: 발신자 확인용
    #   - toRecipients, ccRecipients, bccRecipients: 수신자 전체 확인용 (순수 판정)
    #   - receivedDateTime: 수신 날짜 확인용
    # $top=50: 한 번에 50건씩 조회
    $messagesUrl = "https://graph.microsoft.com/v1.0/users/$UserId/mailFolders/$FolderId/messages?`$filter=$encodedFilter&`$select=id,subject,from,toRecipients,ccRecipients,bccRecipients,receivedDateTime&`$top=50"

    # 페이징 처리: 메일이 50건 이상이면 다음 페이지로 계속 조회
    do {
        try {
            # Graph API 호출하여 메일 목록 가져오기
            $msgResponse = Invoke-RestMethod -Method GET -Uri $messagesUrl -Headers $Headers

            # 반환된 각 메일을 순회
            foreach ($message in $msgResponse.value) {

                # --- 참여자 수집 ---
                # 메일의 모든 참여자(발신자 + To + CC + BCC) 이메일 주소를 배열로 수집
                $participants = @()

                # 발신자(from) 주소 추가
                if ($message.from.emailAddress.address) {
                    $participants += $message.from.emailAddress.address.ToLower()
                }

                # To 수신자 주소 추가
                foreach ($r in $message.toRecipients) {
                    $participants += $r.emailAddress.address.ToLower()
                }

                # CC 수신자 주소 추가
                foreach ($r in $message.ccRecipients) {
                    $participants += $r.emailAddress.address.ToLower()
                }

                # BCC 수신자 주소 추가
                foreach ($r in $message.bccRecipients) {
                    $participants += $r.emailAddress.address.ToLower()
                }

                # 중복 제거 (같은 사람이 To와 CC에 동시에 포함된 경우 등)
                $participants = $participants | Select-Object -Unique

                # --- 순수 판정 로직 ---
                # $isPure: 제3의 외부 도메인 참여자가 없으면 $true (순수 내부 메일)
                # $hasPartner: PartnerDomain 참여자가 1명 이상이면 $true
                $isPure = $true
                $hasPartner = $false

                foreach ($addr in $participants) {
                    # 빈 주소는 건너뛰기
                    if ([string]::IsNullOrWhiteSpace($addr)) { continue }

                    # 참여자의 도메인 추출
                    $addrDomain = ($addr -split "@")[1]

                    # PartnerDomain 목록에 해당하는지 확인 (복수 도메인 지원)
                    # 예: domain01csg.com 또는 aaa.com에 해당하면 파트너로 기록
                    $isPartner = $false
                    foreach ($pd in $PartnerDomains) {
                        if ($addrDomain -eq $pd) {
                            $isPartner = $true
                            break
                        }
                    }

                    if ($isPartner) {
                        # PartnerDomain 참여자 → 파트너 존재 기록
                        $hasPartner = $true
                    }
                    elseif ($addrDomain -eq $MyDomain) {
                        # MyDomain 참여자 → 내부 사용자이므로 무시하고 계속
                        continue
                    }
                    else {
                        # MyDomain도 PartnerDomain도 아닌 제3의 도메인 → 순수하지 않음
                        # 즉시 판정 중단하고 이 메일은 삭제 대상에서 제외
                        $isPure = $false
                        break
                    }
                }

                # 삭제 조건: 순수 내부 메일이고($isPure) + 파트너가 포함되어 있을 때($hasPartner)
                if ($isPure -and $hasPartner) {
                    # DryRun 모드가 아닐 때만 실제 삭제 실행
                    if (-not $DryRun) {
                        try {
                            # Graph API DELETE 호출로 해당 메일 삭제
                            # /users/{사용자}/messages/{메일ID} 엔드포인트 사용
                            Invoke-RestMethod -Method DELETE -Uri "https://graph.microsoft.com/v1.0/users/$UserId/messages/$($message.id)" -Headers $Headers
                        } catch {
                            # 개별 메일 삭제 실패 시 오류를 무시하고 다음 메일로 진행
                            # (권한 부족, 메일이 이미 삭제된 경우 등)
                        }
                    }
                }
            }

            # 다음 페이지 URL 확인 (메일이 50건 이상이면 다음 페이지로 계속)
            $messagesUrl = $msgResponse.'@odata.nextLink'
        } catch {
            # 메일 목록 조회 실패 시 루프 종료
            $messagesUrl = $null
        }
    } while ($messagesUrl)
}

# ============================================================
# 메인 실행부
# 각 대상 사용자에 대해:
#   1) 모든 폴더(하위폴더 포함)를 재귀적으로 조회
#   2) 폴더를 일반 → 보낸편지함 → 지운편지함 순서로 정렬
#   3) 각 폴더에서 조건에 맞는 메일을 삭제
# ============================================================
foreach ($userId in $targetUsers) {

    # 해당 사용자의 모든 메일 폴더 조회 (Inbox 하위폴더, 중첩 하위폴더 모두 포함)
    $allFolders = Get-AllMailFolders -UserId $userId -Headers $headers

    # 폴더 처리 순서 정렬 (기존 스크립트 방식 적용)
    # 1순위: 일반 폴더 (sentitems, deleteditems 제외한 모든 폴더)
    # 2순위: 보낸 편지함 (sentitems) → 삭제 대상에 포함
    # 3순위: 지운 편지함 (deleteditems) → 삭제 대상에 포함
    # 이 순서로 처리하면 일반 폴더에서 삭제된 메일이 지운편지함으로 이동한 뒤
    # 마지막에 지운편지함도 정리되어 완전 삭제됨
    $processList = @()
    $processList += $allFolders | Where-Object { $_.wellKnownName -notin @("sentitems", "deleteditems") }
    $processList += $allFolders | Where-Object { $_.wellKnownName -eq "sentitems" }
    $processList += $allFolders | Where-Object { $_.wellKnownName -eq "deleteditems" }

    # 정렬된 폴더 목록을 순회하며 메일 삭제 처리
    foreach ($folder in $processList) {

        # 지운편지함은 totalItemCount가 0이어도 처리 (다른 폴더에서 삭제된 메일이 유입될 수 있음)
        # 그 외 폴더는 메일이 0건이면 API 호출할 필요 없으므로 건너뛰기
        if ($folder.totalItemCount -eq 0 -and $folder.wellKnownName -ne "deleteditems") { continue }

        # 해당 폴더에서 순수 판정 조건에 맞는 메일 삭제 실행
        # MyDomain과 TargetUPN을 전달하여 참여자 전체 도메인 검증 수행
        Remove-OldPartnerEmails `
            -UserId $userId `
            -FolderId $folder.id `
            -CutoffDate $cutoffDate `
            -PartnerDomains $partnerDomains `
            -MyDomain $MyDomain `
            -TargetUPN $userId `
            -Headers $headers `
            -DryRun $DryRun
    }
}
