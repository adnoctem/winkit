#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.4' }

<#
.SYNOPSIS
  Sends an SMTP message (plain text or HTML) with optional attachments.

.DESCRIPTION
  Sends an email through the System.Net.Mail.SmtpClient directly, without
  relying on the deprecated Send-MailMessage cmdlet. Supports Windows PowerShell 5.1
  and PowerShell 7 without elevation. Substrate provides logging and results.

  Intended use cases include wiring the JSONL result envelopes produced by the
  other winkit scripts (e.g. Test-ADController, Initialize-ADController) into
  operation reports - see the examples.

  When -Credential is supplied it is used for SMTP authentication (the
  password is never written to any output or log). Without it, the client
  connects anonymously, which is the common case for an on-premises relay
  (e.g. an Exchange server or a domain controller relaying for the local
  network).

  Use -DryRun to render and validate the message without sending anything.

.PARAMETER To
  Primary recipient(s), e.g. 'ops@company.com' or 'IT Ops <ops@company.com>'.

.PARAMETER Cc
  Carbon-copy recipient(s).

.PARAMETER Bcc
  Blind carbon-copy recipient(s).

.PARAMETER From
  Sender address. Defaults to winkit@<computername>.

.PARAMETER Subject
  Message subject.

.PARAMETER Body
  Plain-text message body. Ignored when -BodyHtml is supplied.

.PARAMETER BodyHtml
  HTML message body (sent as an HTML message).

.PARAMETER Attachments
  File path(s) to attach. Every path must exist.

.PARAMETER SmtpServer
  SMTP server to send through. Defaults to localhost, which works when the
  machine can reach the local relay directly.

.PARAMETER Port
  SMTP port. Defaults to 25.

.PARAMETER Ssl
  Use SSL/TLS (SmtpClient EnableSsl) for the connection.

.PARAMETER Credential
  Optional credentials for SMTP authentication, as a PSCredential.

.PARAMETER TimeoutSeconds
  Timeout for the send operation. Defaults to 60 seconds.

.PARAMETER DryRun
  Render and validate the message without sending it.

.PARAMETER PassThru
  Return structured operation results.

.EXAMPLE
  PS> ./Send-SMTPMessage.ps1 -To 'ops@company.com' -Subject 'Backup report' -Body 'Backup finished at 02:00.' -SmtpServer exch01.company.com
  Sends a plain-text message through the on-premises Exchange relay.

.EXAMPLE
  PS> ./Send-SMTPMessage.ps1 -To 'ops@company.com' -Subject 'AD health check' -BodyHtml '<h1>AD health</h1><p>See attached report.</p>' -Attachments 'C:\winkit\health.jsonl' -SmtpServer exch01.company.com
  Sends an HTML message with the Test-ADController JSONL envelope attached.

.EXAMPLE
  PS> ./Send-SMTPMessage.ps1 -To 'ops@company.com' -Subject 'Test' -Body 'Dry run.' -DryRun

.LINK
  https://github.com/adnoctem/winkit
  https://nt4admins.de/powershell/e-mail-benachrichtigungen-mit-der-powershell-senden/
  https://learn.microsoft.com/en-us/dotnet/api/system.net.mail.smtpclient
  https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.utility/send-mailmessage

.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT

  Server Core: Supported.
  SYSTEM account: Requires relay access and read permission for attachments.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $true)]
  [string[]]
  $To,

  [Parameter(Mandatory = $false)]
  [string[]]
  $Cc,

  [Parameter(Mandatory = $false)]
  [string[]]
  $Bcc,

  [Parameter(Mandatory = $false)]
  [string]
  $From = "winkit@$env:COMPUTERNAME",

  [Parameter(Mandatory = $true)]
  [string]
  $Subject,

  [Parameter(Mandatory = $false)]
  [string]
  $Body,

  [Parameter(Mandatory = $false)]
  [string]
  $BodyHtml,

  [Parameter(Mandatory = $false)]
  [string[]]
  $Attachments,

  [Parameter(Mandatory = $false)]
  [string]
  $SmtpServer = 'localhost',

  [Parameter(Mandatory = $false)]
  [ValidateRange(1, 65535)]
  [int]
  $Port = 25,

  [Parameter(Mandatory = $false)]
  [switch]
  $Ssl,

  [Parameter(Mandatory = $false)]
  [pscredential]
  $Credential,

  [Parameter(Mandatory = $false)]
  [ValidateRange(1, 3600)]
  [int]
  $TimeoutSeconds = 60,

  [Parameter(Mandatory = $false)]
  [switch]
  $DryRun,

  [Parameter(Mandatory = $false)]
  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force
$ProgressPreference = 'SilentlyContinue'

if ($DryRun) {
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no message will be sent`n" -Color Yellow
}

$_results = New-Object System.Collections.ArrayList

# Build the message once so previews validate the same addresses as a live send.
$message = $null
$client = $null
$attachmentPaths = @()
$action = 'Validate'
$target = 'Recipients'
$sent = $false

try {
  $message = [System.Net.Mail.MailMessage]::new()
  foreach ($recipient in $To) {
    $message.To.Add($recipient)
  }
  foreach ($recipient in $Cc) {
    $message.CC.Add($recipient)
  }
  foreach ($recipient in $Bcc) {
    $message.Bcc.Add($recipient)
  }

  $recipients = @($To) + @($Cc) + @($Bcc) | Where-Object { $_ }
  Add-OperationResult -Results $_results -Target $target -Source 'SMTP' -Action $action -Status 'Completed' -Detail ($recipients -join ', ')

  $target = 'From'
  $message.From = [System.Net.Mail.MailAddress]::new($From)
  $target = 'Subject'
  $message.Subject = $Subject

  $target = 'Body'
  if ($BodyHtml) {
    $message.IsBodyHtml = $true
    $message.Body = $BodyHtml
  }
  elseif ($Body) {
    $message.Body = $Body
  }
  else {
    throw 'No message body specified.'
  }

  foreach ($attachment in $Attachments) {
    $target = $attachment
    $file = Get-Item -LiteralPath $attachment -ErrorAction Stop
    if ($file -isnot [System.IO.FileInfo]) {
      throw 'An attachment must be a file.'
    }
    $attachmentPaths += $file.FullName
  }

  if ($attachmentPaths.Count -gt 0) {
    Add-OperationResult -Results $_results -Target 'Attachments' -Source 'SMTP' -Action $action -Status 'Completed' -Detail ($attachmentPaths -join ', ')
  }

  # Open files and create the SMTP client only after confirmation.
  $action = 'Send'
  $target = $Subject
  if ($PSCmdlet.ShouldProcess(($recipients -join ', '), "Send message via $SmtpServer`:$Port")) {
    foreach ($attachmentPath in $attachmentPaths) {
      $message.Attachments.Add([System.Net.Mail.Attachment]::new($attachmentPath))
    }

    $client = New-Object System.Net.Mail.SmtpClient($SmtpServer, $Port)
    $client.EnableSsl = $Ssl
    $client.Timeout = $TimeoutSeconds * 1000
    if ($Credential) {
      $client.Credentials = $Credential.GetNetworkCredential()
    }

    $client.Send($message)
    $sent = $true
    Add-OperationResult -Results $_results -Target $target -Source 'SMTP' -Action $action -Status 'Completed' -Detail "Sent to $($recipients -join ', ') via $SmtpServer`:$Port."
  }
  else {
    Add-OperationResult -Results $_results -Target $target -Source 'SMTP' -Action $action -Status 'Skipped' -Detail 'Message not sent.'
  }
}
catch {
  Add-OperationResult -Results $_results -Target $target -Source 'SMTP' -Action $action -Status 'Failed' -Detail $_.Exception.Message
  Write-Log -Message $_.Exception.Message -Color Red
}
finally {
  if ($message) {
    $message.Dispose()
  }
  if ($client) {
    $client.Dispose()
  }
}

# ---- Summary ----------------------------------------------------------------

$_operationLog = Write-OperationResultLog -Results $_results -ScriptName 'Send-SMTPMessage' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

$failed = @($_results | Where-Object { $_.Status -eq 'Failed' })
if ($PassThru -or $DryRun) {
  $_results
}

if ($failed.Count -gt 0) {
  Write-Log -Message 'Message could not be sent - see the results above.' -Color Red
  exit 1
}

if ($sent) {
  Write-Log -Message 'Message sent successfully.' -Color Green
}
exit 0
