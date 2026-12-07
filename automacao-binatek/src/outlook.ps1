param([ValidateSet('probe', 'draft', 'verify')][string]$Mode)
$ErrorActionPreference = 'Stop'
$utf8 = [Text.UTF8Encoding]::new($false)
[Console]::InputEncoding = $utf8
[Console]::OutputEncoding = $utf8

$app = $null
$session = $null
$folder = $null
$items = $null
$matches = $null
$candidate = $null
$properties = $null
$marker = $null
$mail = $null
$mutex = $null
$hasLock = $false
$stage = 'conectar'

function Release-Com($object) {
    if ($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object)
    }
}

try {
    if ($Mode -ne 'probe') {
        $data = [Console]::In.ReadToEnd() | ConvertFrom-Json
        if ($data.key -cnotmatch '^[0-9a-f]{64}$' -or
            $data.email -notmatch '^[^\s@;,<>]+@[a-z0-9.-]+\.invalid$' -or
            [string]::IsNullOrWhiteSpace($data.subject) -or
            [string]::IsNullOrWhiteSpace($data.html)) {
            throw 'Dados de teste incompletos ou invalidos.'
        }
    }
    $app = New-Object -ComObject Outlook.Application
    $session = $app.Session
    $folder = $session.GetDefaultFolder(16) # olFolderDrafts
    if ($Mode -eq 'probe') {
        @{ status = 'ready'; version = $app.Version; folder = $folder.Name } | ConvertTo-Json -Compress
        return
    }

    $stage = 'reservar acesso aos rascunhos'
    $mutex = [Threading.Mutex]::new($false, 'Local\BinatekRascunhosOutlook')
    try {
        $hasLock = $mutex.WaitOne(15000)
    } catch [Threading.AbandonedMutexException] {
        $hasLock = $true
    }
    if (-not $hasLock) { throw 'Outra operacao de rascunhos ainda esta em andamento.' }
    $items = $folder.Items
    $stage = 'buscar duplicados'
    $escapedSubject = $data.subject.Replace("'", "''")
    $matches = $items.Restrict("[Subject] = '$escapedSubject'")
    $candidate = $matches.GetFirst()
    while ($null -ne $candidate) {
        try {
            if ($candidate.Class -eq 43) { # olMail
                $properties = $candidate.UserProperties
                $marker = $properties.Find('BinatekDraftKey', $true)
                if ($null -ne $marker -and $marker.Value -ceq $data.key) {
                    if ($Mode -eq 'draft') {
                        @{ status = 'existing'; entryId = $candidate.EntryID } | ConvertTo-Json -Compress
                        return
                    }
                    break
                }
            }
        } finally {
            Release-Com $marker
            Release-Com $properties
            Release-Com $candidate
            $marker = $null
            $properties = $null
            $candidate = $null
        }
        $candidate = $matches.GetNext()
    }

    $stage = 'preencher mensagem'
    $mail = $items.Add('IPM.Note')
    $mail.BodyFormat = 2 # olFormatHTML
    $mail.InternetCodepage = 65001
    $mail.To = $data.email
    $mail.Subject = $data.subject
    $mail.HTMLBody = $data.html
    $properties = $mail.UserProperties
    # AddToFolderFields = false: the key belongs only to this message.
    $marker = $properties.Add('BinatekDraftKey', 1, $false)
    $marker.Value = $data.key
    if ($Mode -eq 'verify') {
        $body = $mail.HTMLBody
        if ($mail.To -ne $data.email -or $mail.Subject -cne $data.subject -or
            -not $body.Contains($data.expectedGreeting) -or
            -not $body.Contains('bina-natal.gif') -or -not $body.Contains('botao-whatsapp.png') -or
            -not $body.Contains('https://wa.me/') -or $marker.Value -cne $data.key -or $mail.EntryID) {
            throw 'Os campos lidos do Outlook diferem dos enviados ao COM.'
        }
        @{ status = 'verified'; version = $app.Version; folder = $folder.Name } | ConvertTo-Json -Compress
        return
    }

    $stage = 'salvar rascunho'
    $mail.Save()
    if (-not $mail.EntryID) {
        throw 'O Outlook nao retornou o identificador do rascunho.'
    }
    @{ status = 'created'; entryId = $mail.EntryID } | ConvertTo-Json -Compress
} catch {
    @{ status = 'error'; stage = $stage; message = $_.Exception.Message } | ConvertTo-Json -Compress
    exit 1
} finally {
    Release-Com $marker
    Release-Com $properties
    Release-Com $candidate
    Release-Com $matches
    Release-Com $mail
    Release-Com $items
    Release-Com $folder
    Release-Com $session
    Release-Com $app
    if ($hasLock) { $mutex.ReleaseMutex() }
    if ($null -ne $mutex) { $mutex.Dispose() }
}
