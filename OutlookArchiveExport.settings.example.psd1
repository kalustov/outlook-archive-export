# Settings for ArchiveExport.ps1 and ArchiveInventory.ps1.
# Copy this file to OutlookArchiveExport.settings.psd1 next to the scripts and fill it in.
# Values given on the command line override these. Text goes in single quotes.
@{
    # Outlook profile to use, e.g. a profile without Cached Exchange Mode for the primary mailbox.
    # If Outlook is not running, the scripts start it in the background with this profile and
    # close it at the end; if Outlook is running with another profile, they use that one and warn.
    # Empty = the running or default profile.
    OutlookProfile = ''

    # Output folder of ArchiveExport.ps1 (empty = 'export' next to the script).
    # Windows environment variables are allowed, e.g. '%USERPROFILE%\MailBackup'.
    OutDir         = ''

    # Additional folders to skip in ArchiveExport.ps1: folder names or paths from the root,
    # wildcards allowed, e.g. @('B2B Invitations', '\Inbox\Newsletters').
    SkipFolder     = @()
}
