# === SETTINGS ===
$folderPath = "C:\Users\YOUR_USERNAME\Invoices" # FOLDER THAT CONTAINS THE FILES YOU WANT TO SEND
$recipient = "recipients@email.com" # Email Address recieving the mail
$sender = "yourEmail@exmaple.com" # Your email
$appPassword = "apppassword" # App password find at https://myaccount.google.com/security
$subjectPrefix = "Invoice"
$bodyText = "Please find the attached invoice."

# === EMAIL LOGIC ===
$smtpServer = "smtp.gmail.com"
$smtpPort = 587

$files = Get-ChildItem -Path $folderPath -File

foreach ($file in $files) {
    try {
        $mail = New-Object System.Net.Mail.MailMessage
        $mail.From = $sender
        $mail.To.Add($recipient)
        $mail.Subject = "$subjectPrefix - $($file.Name)"
        $mail.Body = $bodyText

        # Load attachment
        $attachment = New-Object System.Net.Mail.Attachment($file.FullName)
        $mail.Attachments.Add($attachment)

        $smtp = New-Object System.Net.Mail.SmtpClient($smtpServer, $smtpPort)
        $smtp.EnableSsl = $true
        $smtp.Credentials = New-Object System.Net.NetworkCredential($sender, $appPassword)

        # Send email
        $smtp.Send($mail)

        # Dispose objects to release file lock
        $attachment.Dispose()
        $mail.Dispose()

        # Now safe to delete file
        Remove-Item -Path $file.FullName -Force

    } catch {
        Write-Output "Failed to send $($file.Name): $_"
    }
}

