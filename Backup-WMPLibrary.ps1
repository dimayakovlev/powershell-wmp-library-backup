<#
.SYNOPSIS
    Backs up the Windows Media Player library: metadata, the WMP database
    directory, and WMP playlist folders. Also supports verification of
    existing backups.

.DESCRIPTION
    Creates a backup of everything needed to restore a Windows Media
    Player library on another machine or after a reinstall:

    - The WMP database directory (%LOCALAPPDATA%\Microsoft\Media Player),
      including the library database and, unless skipped, the Art Cache
      and Transcoded Files Cache directories.
    - Common playlist folders under the user's Music library
      ("Playlists" and "My Playlists").
    - The library metadata (tracks, attributes, playlists, and playlist
      members) exported to a single library.json file through the
      Windows Media Player COM automation interface.

    Media files themselves are NOT copied. This is a metadata-only
    backup and is intended to be combined with your own copy of the
    audio files.

    CompletedWithWarnings means the backup operation finished, but
    one or more items or metadata values could not be copied/read; see
    BackupErrors in library.json and Errors in status.json/manifest.json.

    After a successful run the destination contains:

        Database\Microsoft Media Player\...  copy of the WMP database
        Playlists\Source-N\...               copy of playlist folders
        library.json                         exported metadata
        manifest.json                        SHA-256 hashes of all files
                                             except status.json and itself
        status.json                          final status, errors, and
                                             whether manifest was written
        INCOMPLETE.txt                       when the run failed and
                                             -OnFailure Marker was used,
                                             or as an emergency fallback
                                             if status.json cannot be written

    Attribute strings are exported in the same form Windows Media
    Player displays them (for example, "11.12.2026 21:18:36"), so a
    later import back into WMP does not need reformatting.

    Verify mode (-VerifyBackup) reads manifest.json from an existing
    backup and recomputes SHA-256 for every listed file. It validates
    the JSON root, schema version, status, file count, every Files
    entry, exact integer values, canonical relative Windows paths,
    lengths, and SHA-256 strings before using them. Malformed entries
    are reported and skipped; strings and fractional numbers are not
    silently coerced. Rooted paths, traversal, alternate data streams,
    invalid Windows path segments, paths escaping Destination, and
    duplicate normalized paths are rejected. Verify mode checks file
    lengths, missing and extra files (excluding only the root
    manifest.json and status.json), status.json consistency, and
    reparse points in the destination path and backup tree. Reparse
    points in a verified backup are reported and never followed. During
    backup, -ReparsePointMode controls source link handling. Verify mode
    launch WMP, write anything, require an STA host, or create a lock
    file. It exits with code 0 on success or 1 on any discrepancy and
    is intended for regular integrity checks in monitoring or
    scheduled jobs.

    The script requires Windows PowerShell 5.1 in an STA host (the
    default powershell.exe or the ISE) and Windows Media Player
    installed. WMP must be closed, or -ForceCloseWmp must be used so
    the script can stop WMP and the WMP Network Sharing Service itself.
    Verify mode has none of those requirements.

.PARAMETER Destination
    Backup mode: full or relative path where the backup directory will
    be created. The directory must not already exist: the script
    refuses to overwrite an existing destination to avoid clobbering
    a previous backup. Use -Force to replace an existing destination.

    Verify mode (-VerifyBackup): full or relative path to an existing
    backup directory that contains manifest.json. Must exist.

    In backup mode the path must not overlap any of the source
    directories: it must not be equal to, inside, or contain the WMP
    database folder or a discovered playlist folder. This restriction
    applies with and without -Force, and is especially important with
    -Force because an existing destination is deleted before the new
    backup is written.

    In backup mode the destination path must not contain any reparse
    point (symlink or junction) in any of its existing components,
    from the drive root down to the destination itself. A reparse
    point in a parent directory could redirect writes to an
    unexpected location, and the string-based overlap check against
    the source directories would not see it. Source links can be
    followed only through the explicit -ReparsePointMode CopyTarget
    option; destination paths remain strict and reject all reparse
    points, regardless of -Force. If
    the destination exists and its attributes cannot be inspected,
    the script refuses to continue rather than proceed without a
    safety check. Remove the link manually and rerun, or choose a
    different destination.

    Verify mode is read-only. It checks the destination path and backup
    tree for reparse points and never follows them.

    Default: .\WMP-Backup under the current working directory. This
    is convenient for one-off runs from the folder you want the
    backup in, but is tied to the shell's current location and does
    not survive a second run in the same folder. See the .EXAMPLE
    section for dynamically generated timestamped and numbered
    destination directories, as well as absolute paths.

.PARAMETER ReparsePointMode
    Skip (default) omits source reparse points and records warnings.
    CopyTarget follows supported junctions and symbolic links, copying
    their targets under the link's original names. Cloud Files placeholders
    are read through their original paths and may be hydrated by OneDrive.
    Volume mount points and unknown reparse tags are always skipped.
    OneDrive hydration may require network access and download bandwidth.
    Hard links are copied as ordinary files; their shared-link relationship
    is not preserved. VerifyBackup never follows links in the backup tree.

.PARAMETER VerifyBackup
    Verify an existing backup instead of creating a new one. Reads
    manifest.json from Destination, validates its structure, and
    recomputes SHA-256 for every file listed there.

    Structure validation (performed before any file is processed):

        SchemaVersion  required, must equal 1.
        Status         required; must be Completed, CompletedWithWarnings,
                       or Failed. A Failed status itself fails the
                       verification.
        FileCount      required, non-negative integer, must match
                       Files.Count.
        Files          required, must be an array.
        Path           required per entry, non-empty relative string
                       that resolves inside Destination.
        Length         required per entry, non-negative integer.
        SHA256         required per entry, exactly 64 hexadecimal
                       characters.

    A structural error on a field or entry is reported and the field
    or entry is skipped; missing values are never coerced to 0 or an
    empty string. Additional checks performed on the valid entries:
    file existence, file length, file hash, extra files not listed
    in the manifest (besides manifest.json and status.json), and
    status.json consistency (ManifestWritten must be true, Status
    must match the manifest's Status).

    Verify mode does not launch Windows Media Player, does not write
    anything, does not require an STA host, and does not create a lock
    file. It does inspect path components and the backup tree for
    reparse points, but never follows them.

    Exit code 0: every file listed in the manifest exists, has the
    expected length and hash, no extra files were found, no
    structural error was found, and status.json is consistent with
    the manifest. Exit code 1: any discrepancy was found; each
    discrepancy is printed as it is found.

    The following parameters are backup-only and are rejected with
    -VerifyBackup: -Force, -ReparsePointMode, -SkipArtCache, -SkipTranscodedFilesCache,
    -OnFailure, -ForceCloseWmp. -WhatIf and -Confirm are ignored in
    verify mode because verify does not call ShouldProcess.

.PARAMETER Force
    Replace the destination directory if it already exists. Without
    this switch the script refuses to run when the destination is
    already present.

    When -Force is used and the destination exists, its contents are
    permanently deleted after confirmation, before the new backup is
    written. If the new backup then fails, the previous backup is
    gone and the destination will contain only what the failed run
    managed to write (subject to -OnFailure).

    -Force cannot target a filesystem root, the user profile root,
    the Windows directory, or a Program Files directory. Those are
    rejected regardless of this switch. -Force also cannot target a
    directory that overlaps a source directory in any direction (see
    -Destination). The protected-path check and the overlap check
    together make it impossible to wipe the WMP database or a
    playlist folder with a mistyped destination.

    If the existing destination contains any reparse point (symlink
    or junction), -Force refuses to delete it. Remove-Item -Recurse
    -Force behaviour with nested reparse points is not reliably safe
    in Windows PowerShell 5.1: some builds follow junctions and
    delete target contents. Rather than rely on that, the script
    enumerates the tree before deletion and aborts if any reparse
    point is found. The error message lists the found links so the
    user can remove them manually or pick another destination.

    Not valid with -VerifyBackup.

.PARAMETER SkipArtCache
    Do not copy the "Art Cache" directory from the WMP database tree.
    The cache holds album art thumbnails and can be large; Windows
    Media Player regenerates it from the media files. Library
    metadata is not affected.

    Not valid with -VerifyBackup.

.PARAMETER SkipTranscodedFilesCache
    Do not copy the "Transcoded Files Cache" directory from the WMP
    database tree. The cache holds media transcoded by WMP for
    streaming and portable-device sync, and can be very large. It is
    regenerated on demand. Library metadata is not affected.

    Not valid with -VerifyBackup.

.PARAMETER OnFailure
    What to do with the destination directory when the backup ends
    in the Failed state.

    Marker (default) - keep whatever was written and place an
        INCOMPLETE.txt file in the destination root so the backup
        cannot be mistaken for a complete one.
    Delete - remove the entire destination directory. Use this
        when partial backups are never useful.

    Not valid with -VerifyBackup.

.PARAMETER ForceCloseWmp
    If Windows Media Player (wmplayer.exe), the WMP Network Sharing
    worker process (wmpnetwk.exe), or the WMPNetworkSvc service is
    running, stop them before starting the backup. Without this
    switch the script refuses to run while they are active.

    wmplayer.exe is a per-user process: only instances owned by the
    current user are stopped. Ownership is compared by user SID, not
    by the DOMAIN\User string, so the check does not depend on the
    account name format. A wmplayer.exe belonging to another user
    session is not touched, and the run fails with a clear error
    instead. If the SID of either the current user or the process
    owner cannot be determined, the process is NOT stopped and the
    run fails: the script never terminates a process whose owner it
    could not verify. wmpnetwk.exe and WMPNetworkSvc are shared
    across user sessions; stopping them affects everyone on the
    machine.

    Stopping WMPNetworkSvc usually requires an elevated session.

    Not valid with -VerifyBackup.

.INPUTS
    None. This script does not accept pipeline input.

.OUTPUTS
    None. Writes files to the destination directory and console
    status messages. Exits with code 1 on failure when run as a
    separate process; throws a catchable exception when dot-sourced.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1

    Creates a backup in .\WMP-Backup relative to the current working
    directory. The default path is convenient for one-off runs where
    you are already in the folder you want the backup in. A second
    run from the same folder will fail with "Destination already
    exists" until the folder is removed or renamed, or -Force is
    used.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP-2026-12-14'

    Creates a backup at an explicit absolute path. Use this when the
    backup must land on a specific drive or share and you want to
    choose the name yourself.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination (Join-Path 'D:\Backups' `
            ('WMP-' + (Get-Date -Format 'yyyyMMdd-HHmmss')))

    Creates a backup in a directory whose name includes the script
    start time, for example D:\Backups\WMP-20261221-193000.
    Every run gets a new destination, so previous backups are kept
    without needing -Force. The D:\Backups parent directory must
    already exist. The timestamp has one-second precision; do not
    launch two instances in the same second with the same parent path.

.EXAMPLE
    PS> $dest = Join-Path $env:USERPROFILE `
            ('WMP-Backup-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
    PS> .\Backup-WMPLibrary.ps1 -Destination $dest -SkipArtCache -SkipTranscodedFilesCache

    Stores each run in the user's profile root under a timestamped
    name. Same advantages as the timestamped example above, but
    keeps the profile root as the anchor rather than D:\Backups. The
    two cache switches make this a fast metadata-only backup.

.EXAMPLE
    PS> $backupRoot = 'D:\Backups'
    PS> $number = 1
    PS> do {
    >>     $dest = Join-Path $backupRoot ('WMP-Backup-{0:D3}' -f $number)
    >>     $number++
    >> } while (Test-Path -LiteralPath $dest)
    PS> .\Backup-WMPLibrary.ps1 -Destination $dest

    Finds the first unused numbered directory and passes its full path
    to -Destination. For example, if WMP-Backup-001 and
    WMP-Backup-002 already exist, the next run uses WMP-Backup-003.
    The numbering is not limited to three digits: the D3 format is a
    minimum width, so 1000 and higher are also handled. The parent
    directory must already exist. If another process creates the same
    directory after the check but before this script starts, the script
    safely refuses to overwrite it; run the selection block again.

.EXAMPLE
    PS> $dest = Join-Path $env:USERPROFILE 'WMP-Backup'
    PS> .\Backup-WMPLibrary.ps1 -Destination $dest -ForceCloseWmp

    Stores the backup in a fixed folder in the user profile. Simple
    and predictable, and safe to run while WMP is open thanks to
    -ForceCloseWmp. A subsequent run into the same folder will fail
    with "Destination already exists" unless the folder is removed,
    renamed, or -Force is used.

.EXAMPLE
    PS> $dest = Join-Path $PSScriptRoot 'WMP-Backup'
    PS> .\Backup-WMPLibrary.ps1 -Destination $dest

    Stores the backup next to the script. Useful when the script and
    its backups travel together (for example, on a USB stick). Not
    recommended when the script lives in a read-only or shared
    location such as Program Files or a network share without write
    access.

.EXAMPLE
    PS> $dest = Join-Path $PWD ('WMP-Backup-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
    PS> .\Backup-WMPLibrary.ps1 -Destination $dest

    Keeps the "where I launched it" behaviour of the default path but
    makes each run unique with a timestamp, so back-to-back runs do
    not collide. The trade-off is the same as the default: the
    location depends on the shell's current directory.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP' -ReparsePointMode CopyTarget

    Follows supported junctions and symbolic links in the source tree.
    For example, if Music\Playlists is a junction to a OneDrive folder,
    the playlist files are copied into the backup as ordinary files.
    OneDrive cloud placeholders may be hydrated while being copied.
    Unknown reparse tags and volume mount points remain skipped.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP' -Force

    Replaces an existing backup at D:\Backups\WMP. The existing
    directory is deleted after confirmation, before the new backup
    is written. If the existing destination contains any reparse
    point (symlink or junction), the deletion is refused.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP' `
            -Force -ForceCloseWmp -WhatIf

    Shows the plan for a destructive overwrite without deleting
    anything: the ShouldProcess message includes both the removal of
    the existing backup and the process stop.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP-Test' -WhatIf

    Shows the plan, including the size estimate and any processes
    that would be stopped, without creating anything or stopping
    any process.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP' -Confirm

    Asks for confirmation once before starting. The prompt combines
    the process stop (if needed) and the backup into a single action.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP-Test' `
            -OnFailure Delete -ForceCloseWmp

    Deletes the destination directory if the backup fails, instead
    of leaving an INCOMPLETE.txt marker.

.EXAMPLE
    PS> .\Backup-WMPLibrary.ps1 -Destination 'D:\Backups\WMP-2026-12-14' -VerifyBackup

    Verifies an existing backup: validates the structure of
    manifest.json, checks every listed file's hash and length,
    checks for missing files, checks for extra files not listed in
    the manifest, and checks status.json consistency. Exits with
    code 0 on success, 1 on any discrepancy. Does not launch WMP
    and does not write anything.

.EXAMPLE
    PS> $last = Get-ChildItem -Directory 'D:\Backups\WMP-*' |
            Sort-Object LastWriteTimeUtc -Descending |
            Select-Object -First 1 -ExpandProperty FullName
    PS> .\Backup-WMPLibrary.ps1 -Destination $last -VerifyBackup

    Verifies the most recent backup in a folder of timestamped
    backups. Useful as a scheduled integrity check.

.NOTES
    Version    : 1.0
    Author     : Dmitry Yakovlev <web-dimayakovlev@outlook.com>
    Website    : https://github.com/dimayakovlev
    Copyright  : (c) 2026 Dmitry Yakovlev
    License    : MIT
    Requires   : Windows PowerShell 5.1 (Desktop edition), an STA host,
                 and Windows Media Player installed.

    Using -Force is destructive: an existing destination directory
    is permanently deleted before the new backup is written, with no
    way to recover its contents. The deletion is gated by
    ShouldProcess, so -WhatIf and -Confirm both see it explicitly.

    Overlap between Destination and any source directory is rejected
    in both directions, so a destination that contains the WMP
    database (for example %LOCALAPPDATA%) is refused even with -Force.

    Every existing path component of Destination is checked for
    reparse points (symlinks or junctions) from the drive root down,
    including the root itself. If any component is a reparse point,
    the run is refused with or without -Force. This prevents a
    destination such as D:\Backup\WMP from silently being redirected
    elsewhere through D:\Backup as a junction. Source directories
    are handled separately: -ReparsePointMode Skip omits source links,
    while CopyTarget follows supported junctions and symbolic links
    after resolving their targets and checking for overlap with the
    destination. Unknown tags and volume mount points are still skipped.

    -Force also refuses to delete an existing destination whose tree
    contains any reparse point (symlink or junction). Remove-Item
    -Recurse -Force behaviour with nested reparse points is not
    reliably safe in Windows PowerShell 5.1: some builds follow
    junctions and delete target contents. Rather than rely on that,
    the script enumerates the tree before deletion and aborts if any
    reparse point is found; the error message lists the found links.

    -ForceCloseWmp stops WMPNetworkSvc and wmpnetwk.exe, which are
    shared across user sessions. Only wmplayer.exe is scoped to the
    current user: a wmplayer.exe owned by another user, or one whose
    owner cannot be determined, is not touched, and the run fails
    with a clear error instead. Ownership of wmplayer.exe is compared
    by user SID, not by the DOMAIN\User string, so the check does
    not depend on account name format. If the SID of either the
    current user or the process owner cannot be determined, the
    process is NOT stopped.

    The write order is library.json, then manifest.json, then
    status.json. manifest.json lists SHA-256 hashes of every file
    except status.json and itself. status.json is written last and
    reports the final status, all accumulated errors, and whether
    manifest.json was written successfully (ManifestWritten). This
    avoids a circular dependency between the two files and means a
    manifest failure is still visible in status.json.

    If status.json itself cannot be written, INCOMPLETE.txt is
    written as a last-resort marker regardless of -OnFailure. For
    -OnFailure Delete the destination is also removed; if that
    removal fails, a warning is printed and INCOMPLETE.txt remains
    as the fallback marker. Because this fallback INCOMPLETE.txt is
    created AFTER manifest.json has already been generated, it is
    not included in the manifest's file hash list. This affects only
    the emergency marker, not the integrity of the main data
    (library.json, the copied database, and the playlist folders):
    those files were hashed before manifest.json was written. If the
    manifest hash list must cover every file in the destination,
    re-run the backup after resolving the status.json write failure.

    -VerifyBackup validates the manifest structure before using its
    contents: SchemaVersion must be the integer 1, Status must be a
    string containing Completed, CompletedWithWarnings, or Failed
    (a Failed status fails verification), FileCount must be a
    non-negative integer matching Files.Count, Files must be an
    array, and each entry must be an object with a canonical relative
    Path, non-negative integer Length, and 64-character hexadecimal
    SHA256. Missing or malformed fields are reported and the
    associated entry is skipped; strings and fractional numbers are
    never coerced to integers. Manifest paths that are rooted, escape
    Destination, contain traversal/ADS/invalid Windows path segments,
    or duplicate another normalized path are rejected. Verify mode
    recomputes SHA-256 for every listed file, checks file lengths,
    reports missing and extra files (excluding only the root
    manifest.json and status.json), and checks status.json
    consistency (SchemaVersion=1, ManifestWritten is Boolean true,
    and Status matches the manifest). Reparse points in the path or
    backup tree are reported and never followed. Verify mode does not
    launch WMP, write anything, require an STA host, or create a lock
    file. Exit code 0 on success, 1 on any discrepancy. Backup-only
    parameters (-Force, -SkipArtCache, -SkipTranscodedFilesCache,
    -OnFailure, -ForceCloseWmp) are rejected with -VerifyBackup.

    The pre-flight size estimate is strict: a directory in the source
    tree that cannot be enumerated aborts the run before anything is
    written, matching the behaviour of the copy phase. This guarantees
    the free-space check is never based on a silently underestimated
    size. Fix permissions or exclude the directory via -SkipArtCache /
    -SkipTranscodedFilesCache if applicable.

    The free-space pre-check is skipped for network destinations
    (UNC paths), because DriveInfo.AvailableFreeSpace is not available
    for a network share. A warning is emitted in that case so the
    user is not left assuming the check was performed.

    If the destination fills up between the pre-check and the copy,
    the copy step reports a clear "Not enough space on the
    destination drive" error and the backup fails with that message.
    The pre-check is a best-effort hint, not a guarantee.

    During manifest hashing each file's Length and LastWriteTimeUtc
    are re-read after the hash is computed. If either changed, the
    manifest is treated as failed: the recorded hash would not match
    the file's current content.

    Numeric fields such as DurationSeconds are written as JSON numbers
    using the invariant culture. Attribute strings inside Attributes
    are written exactly as Windows Media Player returns them and may
    therefore use the locale-specific number and date formats of the
    machine that produced the backup.

    A per-destination lock file is created in %TEMP% using File.Open
    with FileMode.CreateNew and FileShare.None. CreateNew is atomic:
    if the file already exists (another backup is running, or a stale
    lock remains from a crashed run), the open fails with a
    lock-contention error and the existing lock file's metadata is
    included in the message when it is readable. If the file does not
    exist and the open still fails, that is not a contention error
    but an environment problem (access denied to the temp directory,
    disk full, temp directory unavailable), and it is reported as
    such. The lock file contains ProcessId, ComputerName, UserName,
    UserSid, CreatedUtc, and Destination so a stale lock can be
    identified. The process ID is informational only: the script
    does not auto-remove the lock file based on it, because PIDs can
    be reused. The stream is disposed and the file removed on exit.
    The lock coordinates runs that use the same user's TEMP directory;
    it is not machine-wide and is not distributed across computers or
    different Windows users. If the script was killed hard, delete the
    lock file manually; a subsequent run reports its full path and,
    if readable, its contents.

    JSON files are written as UTF-8 without BOM. The manifest lists
    SHA-256 hashes of every file in the destination except status.json
    and manifest.json itself. The one exception is the emergency
    INCOMPLETE.txt written after a status.json failure: see above.
#>

#requires -Version 5.1
#requires -PSEdition Desktop

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$Destination = (Join-Path $PWD 'WMP-Backup'),

    [Parameter()]
    [switch]$VerifyBackup,

    [Parameter()]
    [ValidateSet('Skip', 'CopyTarget')]
    [string]$ReparsePointMode = 'Skip',

    [Parameter()]
    [switch]$Force,

    [Parameter()]
    [switch]$SkipArtCache,

    [Parameter()]
    [switch]$SkipTranscodedFilesCache,

    [Parameter()]
    [ValidateSet('Marker', 'Delete')]
    [string]$OnFailure = 'Marker',

    [Parameter()]
    [switch]$ForceCloseWmp
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Release-ComObject {
    <#
    .SYNOPSIS
        Releases a COM object if it is one, swallowing any error.
    #>
    param(
        [AllowNull()]
        [object]$Object
    )

    if ($null -ne $Object) {
        try {
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($Object)) {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
            }
        }
        catch {
            Write-Verbose "Could not release COM object: $($_.Exception.Message)"
        }
    }
}

function Format-ErrorDetail {
    <#
    .SYNOPSIS
        Builds a diagnostic string from an ErrorRecord: full exception
        chain plus the script stack trace.
    #>
    param(
        [Parameter(Mandatory)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord
    )

    return @(
        $ErrorRecord.Exception.ToString()
        $ErrorRecord.ScriptStackTrace
    ) -join [Environment]::NewLine
}

# Win32 helpers are required because Windows PowerShell 5.1 / .NET Framework
# does not expose FileSystemInfo.LinkTarget. A normal handle follows links
# and returns the final path; OPEN_REPARSE_POINT exposes the reparse tag.
if (-not ('WmpBackup.NativeReparse' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
namespace WmpBackup {
    public static class NativeReparse {
        const uint FILE_READ_ATTRIBUTES = 0x0080;
        const uint GENERIC_READ = 0x80000000;
        const uint SHARE = 0x1 | 0x2 | 0x4;
        const uint OPEN_EXISTING = 3;
        const uint BACKUP_SEMANTICS = 0x02000000;
        const uint OPEN_REPARSE_POINT = 0x00200000;
        const uint FSCTL_GET_REPARSE_POINT = 0x000900A8;
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        static extern IntPtr CreateFile(string name, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
        [DllImport("kernel32.dll", SetLastError=true)] static extern bool CloseHandle(IntPtr handle);
        [DllImport("kernel32.dll", SetLastError=true)]
        static extern bool DeviceIoControl(IntPtr handle, uint code, IntPtr input, uint inputSize, byte[] output, uint outputSize, out uint returned, IntPtr overlapped);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        static extern uint GetFinalPathNameByHandle(IntPtr handle, StringBuilder path, uint length, uint flags);
        static IntPtr Open(string path, bool reparse, uint access) {
            uint flags = BACKUP_SEMANTICS | (reparse ? OPEN_REPARSE_POINT : 0);
            IntPtr h = CreateFile(path, access, SHARE, IntPtr.Zero, OPEN_EXISTING, flags, IntPtr.Zero);
            if (h == new IntPtr(-1)) throw new Win32Exception(Marshal.GetLastWin32Error());
            return h;
        }
        public static uint GetReparseTag(string path) {
            IntPtr h = Open(path, true, GENERIC_READ);
            try {
                byte[] buffer = new byte[16384]; uint returned;
                if (!DeviceIoControl(h, FSCTL_GET_REPARSE_POINT, IntPtr.Zero, 0, buffer, (uint)buffer.Length, out returned, IntPtr.Zero))
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                if (returned < 4) throw new InvalidOperationException("Reparse data is too short.");
                return BitConverter.ToUInt32(buffer, 0);
            } finally { CloseHandle(h); }
        }
        public static string GetFinalPath(string path) {
            IntPtr h = Open(path, false, FILE_READ_ATTRIBUTES);
            try {
                StringBuilder b = new StringBuilder(32768);
                uint n = GetFinalPathNameByHandle(h, b, (uint)b.Capacity, 0);
                if (n == 0 || n >= b.Capacity) throw new Win32Exception(Marshal.GetLastWin32Error());
                string result = b.ToString();
                if (result.StartsWith("\\\\?\\UNC\\", StringComparison.OrdinalIgnoreCase)) result = "\\\\" + result.Substring(8);
                else if (result.StartsWith("\\\\?\\", StringComparison.OrdinalIgnoreCase) && result.Length >= 7 && Char.IsLetter(result[4]) && result[5] == ':') result = result.Substring(4);
                return result;
            } finally { CloseHandle(h); }
        }
    }
}
'@ -ErrorAction Stop
}

function Get-ReparsePointInfo {
    param([Parameter(Mandatory)][string]$Path)
    $item = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
    if (-not ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { return $null }
    try { $tag = [WmpBackup.NativeReparse]::GetReparseTag($Path) }
    catch {
        return [PSCustomObject]@{ Path=$Path; Tag='unreadable'; TagValue=$null; Kind='Unknown'; Supported=$false; IsCloud=$false; TargetPath=$null; IsDirectory=[bool]$item.PSIsContainer }
    }

    $kind = 'Unknown'; $supported = $false; $cloud = $false; $target = $null
    if ($tag -eq [uint32]2684354563) {
        # MOUNT_POINT tag is shared by junctions and volume mount points.
        try { $target = [WmpBackup.NativeReparse]::GetFinalPath($Path) }
        catch { return [PSCustomObject]@{ Path=$Path; Tag=('0x{0:X8}' -f $tag); TagValue=$tag; Kind='UnresolvedJunction'; Supported=$false; IsCloud=$false; TargetPath=$null; IsDirectory=[bool]$item.PSIsContainer } }
        $targetRoot = [System.IO.Path]::GetPathRoot($target)
        if ($target.StartsWith('\\?\Volume{', [StringComparison]::OrdinalIgnoreCase) -or
            ($targetRoot -and $target.TrimEnd('\','/').Equals($targetRoot.TrimEnd('\','/'), [StringComparison]::OrdinalIgnoreCase))) {
            $kind = 'MountPoint'
        } else { $kind = 'Junction'; $supported = $true }
    }
    elseif ($tag -eq [uint32]2684354572) {
        $kind = 'SymbolicLink'; $supported = $true
        try {
            $target = [WmpBackup.NativeReparse]::GetFinalPath($Path)
            $targetRoot = [System.IO.Path]::GetPathRoot($target)
            if ($targetRoot -and $target.TrimEnd('\','/').Equals($targetRoot.TrimEnd('\','/'), [StringComparison]::OrdinalIgnoreCase)) {
                $kind = 'MountPoint'; $supported = $false
            }
        }
        catch { $kind = 'UnresolvedSymbolicLink'; $supported = $false; $target = $null }
    }
    else {
        # CLOUD / CLOUD_1..CLOUD_8 and corresponding newer cloud tags.
        $cloudBase = ([uint32]$tag -band [uint32]4026535935)
        if ($cloudBase -eq [uint32]2415919130 -or $cloudBase -eq [uint32]2415919132) {
            $kind = 'CloudPlaceholder'; $supported = $true; $cloud = $true
            $target = [System.IO.Path]::GetFullPath($Path)
        }
    }
    $isDirectory = [bool]$item.PSIsContainer
    if (-not [string]::IsNullOrWhiteSpace($target)) {
        $targetAttributes = Get-PathAttributesOrNull -Path $target
        if ($null -ne $targetAttributes) {
            $isDirectory = [bool]($targetAttributes -band [System.IO.FileAttributes]::Directory)
        }
    }
    return [PSCustomObject]@{ Path=$Path; Tag=('0x{0:X8}' -f $tag); TagValue=$tag; Kind=$kind; Supported=$supported; IsCloud=$cloud; TargetPath=$target; IsDirectory=$isDirectory }
}

function Resolve-FinalFileSystemPath {
    param([Parameter(Mandatory)][string]$Path)
    return [WmpBackup.NativeReparse]::GetFinalPath([System.IO.Path]::GetFullPath($Path))
}

function Test-PathOverlap {
    param([Parameter(Mandatory)][string]$PathA,[Parameter(Mandatory)][string]$PathB)
    $a = [System.IO.Path]::GetFullPath($PathA)
    $b = [System.IO.Path]::GetFullPath($PathB)
    $rootA = [System.IO.Path]::GetPathRoot($a)
    $rootB = [System.IO.Path]::GetPathRoot($b)
    if ($a.Length -gt $rootA.Length) { $a = $a.TrimEnd('\','/') }
    if ($b.Length -gt $rootB.Length) { $b = $b.TrimEnd('\','/') }
    $sep = [System.IO.Path]::DirectorySeparatorChar
    $aPrefix = if ($a.EndsWith($sep)) { $a } else { $a + $sep }
    $bPrefix = if ($b.EndsWith($sep)) { $b } else { $b + $sep }
    return ($a.Equals($b,[StringComparison]::OrdinalIgnoreCase) -or
        $a.StartsWith($bPrefix,[StringComparison]::OrdinalIgnoreCase) -or
        $b.StartsWith($aPrefix,[StringComparison]::OrdinalIgnoreCase))
}

function Get-PathAttributesOrNull {
    <#
    .SYNOPSIS
        Gets filesystem attributes, returning null only when a path or
        one of its parent directories genuinely does not exist.

    .DESCRIPTION
        Test-Path can return false for inaccessible paths on some
        providers/filesystem conditions. Safety checks must distinguish
        absence from access errors, so this helper uses the .NET file
        system API and lets all errors other than not-found propagate.
    #>
    param([Parameter(Mandatory)][string]$Path)

    try {
        return [System.IO.File]::GetAttributes($Path)
    }
    catch [System.IO.FileNotFoundException] {
        return $null
    }
    catch [System.IO.DirectoryNotFoundException] {
        return $null
    }
}

function Get-ReparsePointInPath {
    <#
    .SYNOPSIS
        Returns the first existing path component that is a reparse
        point, or $null if none is found.

    .DESCRIPTION
        Checks the filesystem root and every existing component,
        starting at the drive root (or UNC share root) and walking
        down. Stops at the first component that does not exist: any
        deeper component would have to be created through the
        non-existing one, so a reparse point further down the chain
        cannot matter until the intervening components exist.

        The root is kept intact with its separator during the walk.
        A drive root such as C:\ must never be stripped to C: — C:
        is a drive-relative path (relative to the current directory
        of drive C), not an absolute path, and Join-Path with C:
        would resolve to the wrong location.

        Fails closed: if a component exists but its attributes cannot
        be read, the function throws. Refusing to proceed without the
        safety check is safer than assuming the component is a normal
        directory.

        This helper only detects reparse points. Source-copy mode may
        resolve supported targets through Win32 helpers; destination and
        verification paths remain strict and reject reparse points.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $fullPath = [System.IO.Path]::GetFullPath($Path)
    $root = [System.IO.Path]::GetPathRoot($fullPath)

    if ([string]::IsNullOrEmpty($root)) {
        throw "Could not determine filesystem root for path: $Path"
    }

    # Keep the root separator. C:\ must never become C:, which is a
    # drive-relative path rather than an absolute one.
    $remaining = $fullPath.Substring($root.Length).TrimStart('\', '/')

    # Check the root itself. A reparse point at the root is rare but
    # possible (subst drives, symlinked volumes, redirected shares).
    try {
        $rootAttributes = Get-PathAttributesOrNull -Path $root
        if ($null -ne $rootAttributes -and
            ($rootAttributes -band [System.IO.FileAttributes]::ReparsePoint)) {
            return $root
        }
    }
    catch {
        throw ("Could not inspect filesystem root '$root': " +
            "$($_.Exception.Message). Refusing to continue.")
    }

    if ([string]::IsNullOrEmpty($remaining)) {
        return $null
    }

    $segments = $remaining.Split(
        [char[]]@('\', '/'),
        [System.StringSplitOptions]::RemoveEmptyEntries
    )

    $current = $root

    foreach ($segment in $segments) {
        $current = Join-Path $current $segment

        try {
            $attributes = Get-PathAttributesOrNull -Path $current
        }
        catch {
            throw ("Could not inspect path component '$current': " +
                "$($_.Exception.Message). Refusing to continue.")
        }

        if ($null -eq $attributes) {
            # This component does not exist; nothing deeper can
            # exist either. Stop walking.
            break
        }

        if ($attributes -band [System.IO.FileAttributes]::ReparsePoint) {
            return $current
        }
    }

    return $null
}

function Get-ReparsePointsInPath {
    <# Returns every existing reparse-point component in a path, not only the first. #>
    param([Parameter(Mandatory)][string]$Path)
    $found = [System.Collections.Generic.List[string]]::new()
    $full = [System.IO.Path]::GetFullPath($Path)
    $root = [System.IO.Path]::GetPathRoot($full)
    if ([string]::IsNullOrWhiteSpace($root)) { throw "Could not determine filesystem root for path: $Path" }

    try {
        $rootAttributes = Get-PathAttributesOrNull -Path $root
        if ($null -ne $rootAttributes -and
            ($rootAttributes -band [System.IO.FileAttributes]::ReparsePoint)) { $found.Add($root) }
    }
    catch { throw "Could not inspect filesystem root '$root': $($_.Exception.Message)" }

    $remaining = $full.Substring($root.Length).TrimStart('\','/')
    if ([string]::IsNullOrEmpty($remaining)) { return @($found.ToArray()) }
    $current = $root
    foreach ($segment in $remaining.Split([char[]]@('\','/'), [System.StringSplitOptions]::RemoveEmptyEntries)) {
        $current = Join-Path $current $segment
        try { $attributes = Get-PathAttributesOrNull -Path $current }
        catch { throw "Could not inspect path component '$current': $($_.Exception.Message)" }
        if ($null -eq $attributes) { break }
        if ($attributes -band [System.IO.FileAttributes]::ReparsePoint) { $found.Add($current) }
    }
    return @($found.ToArray())
}

function Get-ReparsePointsInTree {
    <#
    .SYNOPSIS
        Returns all reparse points (junctions, symbolic links) found
        under a directory, recursively.

    .DESCRIPTION
        Used before -Force deletes an existing destination. Remove-Item
        -Recurse -Force behaviour with nested reparse points is not
        reliably safe in Windows PowerShell 5.1: some builds follow
        junctions and delete target contents. Rather than rely on
        that, the script refuses to delete a destination that contains
        any reparse point.

        The walk does not descend into reparse points: once a link is
        found, it is recorded and the walk continues with its siblings,
        not with the link target. This avoids loops and avoids reading
        outside the destination tree.

        Fail closed: if a directory in the tree cannot be enumerated,
        the function throws. Refusing to delete a destination whose
        contents could not be fully inspected is safer than assuming
        the unseen part is clean.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $result = [System.Collections.Generic.List[string]]::new()

    $rootLink = Get-ReparsePointInPath -Path $Path
    if ($rootLink) {
        throw "Cannot inspect tree through reparse point '$rootLink'."
    }

    $treeRootItem = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
    if (-not $treeRootItem.PSIsContainer) {
        throw "Expected a directory while scanning for reparse points: $Path"
    }

    $stack = [System.Collections.Generic.Stack[string]]::new()
    $stack.Push($Path)

    while ($stack.Count -gt 0) {
        $current = $stack.Pop()

        try {
            $entries = Get-ChildItem -LiteralPath $current -Force -ErrorAction Stop
        }
        catch {
            throw ("Could not enumerate '$current' while checking for reparse points: " +
                "$($_.Exception.Message). Refusing to delete the destination.")
        }

        foreach ($entry in $entries) {
            if ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                $result.Add($entry.FullName)
                # Do not descend into the link target.
                continue
            }

            if ($entry.PSIsContainer) {
                $stack.Push($entry.FullName)
            }
        }
    }

    return $result
}

function Get-StrictJsonInteger {
    <#
    .SYNOPSIS
        Validates a JSON numeric value as an exact Int64 integer.

    .DESCRIPTION
        Rejects strings, Booleans, fractional values, NaN, infinity,
        and values outside the Int64 range. ConvertFrom-Json in
        Windows PowerShell 5.1 normally produces Int64 for integer
        tokens and Double for fractional/exponent tokens.
    #>
    param(
        [AllowNull()]
        [object]$Value
    )

    if ($null -eq $Value -or $Value -is [bool] -or $Value -is [string]) {
        return [PSCustomObject]@{ Valid = $false; Value = $null }
    }

    $numericTypes = @(
        [byte], [sbyte], [int16], [uint16], [int32], [uint32],
        [int64], [uint64], [single], [double], [decimal]
    )
    $isNumeric = $false
    foreach ($type in $numericTypes) {
        if ($type.IsInstanceOfType($Value)) {
            $isNumeric = $true
            break
        }
    }
    if (-not $isNumeric) {
        return [PSCustomObject]@{ Valid = $false; Value = $null }
    }

    try {
        if ($Value -is [double] -or $Value -is [single]) {
            $number = [double]$Value
            if ([double]::IsNaN($number) -or
                [double]::IsInfinity($number) -or
                [math]::Truncate($number) -ne $number -or
                $number -ge 9223372036854775808.0 -or
                $number -lt -9223372036854775808.0) {
                return [PSCustomObject]@{ Valid = $false; Value = $null }
            }
        }
        elseif ($Value -is [decimal]) {
            if ([decimal]::Truncate([decimal]$Value) -ne [decimal]$Value -or
                [decimal]$Value -gt [decimal]([long]::MaxValue) -or
                [decimal]$Value -lt [decimal]([long]::MinValue)) {
                return [PSCustomObject]@{ Valid = $false; Value = $null }
            }
        }
        elseif ($Value -is [uint64] -and [decimal]$Value -gt [decimal]([long]::MaxValue)) {
            return [PSCustomObject]@{ Valid = $false; Value = $null }
        }

        $parsed = [long]$Value
        return [PSCustomObject]@{ Valid = $true; Value = $parsed }
    }
    catch {
        return [PSCustomObject]@{ Valid = $false; Value = $null }
    }
}

function Get-TreeFilesWithoutFollowingReparsePoints {
    <#
    .SYNOPSIS
        Enumerates files without descending into reparse points.

    .DESCRIPTION
        Returns Files and ReparsePoints arrays. Directory enumeration
        errors are fatal so callers never mistake an incomplete walk
        for a complete inventory. Reparse points are recorded and
        never traversed.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $rootLink = Get-ReparsePointInPath -Path $Path
    if ($rootLink) {
        throw "Cannot enumerate tree through reparse point '$rootLink'."
    }

    $treeRootItem = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
    if (-not $treeRootItem.PSIsContainer) {
        throw "Expected a directory while enumerating files: $Path"
    }

    $files = [System.Collections.Generic.List[object]]::new()
    $reparsePoints = [System.Collections.Generic.List[string]]::new()
    $stack = [System.Collections.Generic.Stack[string]]::new()
    $stack.Push($Path)

    while ($stack.Count -gt 0) {
        $current = $stack.Pop()
        try {
            $entries = Get-ChildItem -LiteralPath $current -Force -ErrorAction Stop
        }
        catch {
            throw ("Could not enumerate '$current': $($_.Exception.Message)")
        }

        foreach ($entry in $entries) {
            if ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                $reparsePoints.Add($entry.FullName)
                continue
            }

            if ($entry.PSIsContainer) {
                $stack.Push($entry.FullName)
            }
            else {
                $files.Add($entry)
            }
        }
    }

    return [PSCustomObject]@{
        Files         = @($files.ToArray())
        ReparsePoints = @($reparsePoints.ToArray())
    }
}

function Remove-BackupDirectorySafely {
    <#
    .SYNOPSIS
        Removes a backup directory only after confirming its tree has
        no reparse points.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $rootLink = Get-ReparsePointInPath -Path $Path
    if ($rootLink) {
        throw "Refusing to remove '$Path' because its path contains a reparse point: $rootLink"
    }

    $links = @(Get-ReparsePointsInTree -Path $Path)
    if ($links.Count -gt 0) {
        throw ("Refusing to remove '$Path' because it contains reparse points: " +
            ($links -join '; '))
    }

    Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop
}

function Test-DiskFullError {
    <#
    .SYNOPSIS
        Returns $true if the given ErrorRecord looks like a disk-full
        condition.

    .DESCRIPTION
        Two independent checks are used: the Win32 HRESULT of the
        exception and of its inner exceptions (ERROR_DISK_FULL =
        0x80070070, ERROR_HANDLE_DISK_FULL = 0x80070027), and a
        message match as a fallback for exceptions whose HRESULT was
        not set by the producing layer. The HRESULT check is the
        primary one; the message match is best-effort and may not
        fire under non-English locales.
    #>
    param(
        [Parameter(Mandatory)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord
    )

    $ex = $ErrorRecord.Exception
    while ($null -ne $ex) {
        if ($ex.HResult -eq -2147024784 -or $ex.HResult -eq -2147024857) {
            return $true
        }
        if ($ex.Message -match 'not enough space|insufficient space|disk is full|disk full') {
            return $true
        }
        $ex = $ex.InnerException
    }
    return $false
}

function Write-IncompleteMarker {
    <#
    .SYNOPSIS
        Writes INCOMPLETE.txt into the destination so a partial backup
        cannot be mistaken for a complete one.

    .DESCRIPTION
        The marker is normally written before the manifest is
        generated, so it appears in the manifest's file hash list.
        The one exception is the emergency call from the status.json
        failure handler: at that point manifest.json has already
        been written, and the marker is created afterwards, so it is
        not listed in the manifest. This is intentional: rewriting
        the manifest after status.json would create a circular
        dependency between the two files. The marker is still a
        visible signal on disk that the backup is incomplete.
    #>
    param(
        [Parameter(Mandatory)][string]$Destination,
        [Parameter(Mandatory)][string]$Status,
        [AllowNull()][string]$FatalError,
        [Parameter(Mandatory)][System.Collections.Generic.List[string]]$Errors
    )

    try {
        $markerPath = Join-Path $Destination 'INCOMPLETE.txt'
        $markerLink = Get-ReparsePointInPath -Path $markerPath
        if ($markerLink) {
            throw "Refusing to write incomplete marker through reparse point '$markerLink'."
        }
        $markerText = @(
            'This backup is incomplete.'
            ''
            "Status     : $Status"
            "CreatedUtc : $([DateTime]::UtcNow.ToString('o'))"
            "FatalError : $FatalError"
            "ErrorCount : $($Errors.Count)"
            ''
            'See status.json and manifest.json in this directory for details.'
        ) -join [Environment]::NewLine

        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($markerPath, $markerText, $utf8NoBom)

        Write-Warning "Backup is incomplete. Marker written: $markerPath"
    }
    catch {
        Write-Warning "Could not write INCOMPLETE.txt: $($_.Exception.Message)"
    }
}

function Get-WmpAttributes {
    <#
    .SYNOPSIS
        Reads all attributes exposed by a WMP media or playlist object.

    .DESCRIPTION
        Single-value attributes are read via getItemInfo(), which
        returns the string exactly as Windows Media Player displays
        it. This matters for round-tripping values such as
        AcquisitionTime: getItemInfoByType() returns a typed DateTime
        that is reformatted to a different locale style and can lose
        a second of precision.

        Multi-value attributes (multiple genres, artists, and so on)
        are read via getItemInfoByType() so every stored value is
        captured, and each value is coerced to string so the JSON
        writer emits plain strings instead of typed .NET literals.
    #>
    param(
        [Parameter(Mandatory)]
        [object]$Item,

        [AllowNull()]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]]$Warnings
    )

    $attributes = [ordered]@{}
    $attributeCount = 0

    try {
        $attributeCount = [int]$Item.attributeCount
    }
    catch {
        $message = "Object does not expose attributeCount: $($_.Exception.Message)"
        Write-Verbose $message
        if ($null -ne $Warnings) { $Warnings.Add($message) }
        return $attributes
    }

    for ($i = 0; $i -lt $attributeCount; $i++) {
        try {
            $name = [string]$Item.getAttributeName($i)
        }
        catch {
            $message = "Could not read attribute name at index ${i}: $($_.Exception.Message)"
            Write-Verbose $message
            if ($null -ne $Warnings) { $Warnings.Add($message) }
            continue
        }

        if ([string]::IsNullOrWhiteSpace($name)) {
            continue
        }

        $values = [System.Collections.Generic.List[object]]::new()

        # The language argument is required by the COM API.
        $valueCount = 0
        $countRead = $false
        try {
            $valueCount = [int]$Item.getAttributeCountByType($name, '')
            $countRead = $true
        }
        catch {
            $message = "Could not get value count for '$name': $($_.Exception.Message)"
            Write-Verbose $message
            if ($null -ne $Warnings) { $Warnings.Add($message) }
        }

        if ($countRead -and $valueCount -gt 1) {
            for ($j = 0; $j -lt $valueCount; $j++) {
                try {
                    $value = $Item.getItemInfoByType($name, '', $j)
                    if ($null -ne $value) {
                        $values.Add([string]$value)
                    }
                }
                catch {
                    $message = "Could not read '$name' value ${j}: $($_.Exception.Message)"
                    Write-Verbose $message
                    if ($null -ne $Warnings) { $Warnings.Add($message) }
                }
            }
        }
        else {
            try {
                $value = $Item.getItemInfo($name)
                if ($null -ne $value) {
                    $valueString = [string]$value
                    if (-not [string]::IsNullOrEmpty($valueString)) {
                        $values.Add($valueString)
                    }
                }
            }
            catch {
                $message = "Could not read attribute '$name': $($_.Exception.Message)"
                Write-Verbose $message
                if ($null -ne $Warnings) { $Warnings.Add($message) }
            }
        }

        $attributes[$name] = @($values.ToArray())
    }

    return $attributes
}

function Set-FollowedReparsePointResult {
    param(
        [System.Collections.Generic.List[object]]$Items,
        [string]$SourceRoot,
        [string]$Result
    )
    if ($null -eq $Items -or [string]::IsNullOrWhiteSpace($SourceRoot)) { return }
    foreach ($entry in $Items) {
        if ([string]::Equals([string]$entry.SourceRoot, $SourceRoot, [StringComparison]::OrdinalIgnoreCase)) {
            $entry.Result = $Result
        }
    }
}

function Copy-BackupDirectory {
    <# Copies a directory tree; CopyTarget follows supported source links. #>
    param(
        [Parameter(Mandatory)][string]$Source,
        [Parameter(Mandatory)][string]$Target,
        [string[]]$ExcludeTopLevel = @(),
        [System.Collections.Generic.List[string]]$SkippedReparsePoints,
        [System.Collections.Generic.List[object]]$FollowedReparsePoints,
        [string]$ReparsePointMode = 'Skip',
        [string]$DestinationRoot,
        [string]$SourceRoot,
        [string[]]$AncestorTargets = @(),
        [int]$Depth = 0
    )

    if ($Depth -gt 64) {
        if ($null -ne $SkippedReparsePoints) { $SkippedReparsePoints.Add("DepthLimit: $Source") }
        Write-Warning "Maximum traversal depth exceeded; skipped: $Source"
        return $true
    }
    if ([string]::IsNullOrWhiteSpace($SourceRoot)) { $SourceRoot = $Source }
    $sourceItem = Get-Item -LiteralPath $Source -Force -ErrorAction Stop
    if ($sourceItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
        $info = Get-ReparsePointInfo -Path $Source
        if ($ReparsePointMode -eq 'Skip' -or -not $info.Supported -or $info.Kind -eq 'MountPoint') {
            if ($null -ne $SkippedReparsePoints) { $SkippedReparsePoints.Add($Source) }
            return $true
        }
        if (-not $info.IsCloud) { $Source = $info.TargetPath }
        if ($null -ne $FollowedReparsePoints) {
            $FollowedReparsePoints.Add([PSCustomObject]@{ LinkPath=$sourceItem.FullName; TargetPath=$Source; Type=$info.Kind; Tag=$info.Tag; SourceRoot=$SourceRoot; Result='Pending' })
        }
    }

    $sourceFull = [System.IO.Path]::GetFullPath($Source)
    if ($DestinationRoot -and (Test-PathOverlap -PathA $sourceFull -PathB $DestinationRoot)) {
        throw "Source/reparse target overlaps backup destination: '$sourceFull'."
    }
    foreach ($ancestor in $AncestorTargets) {
        if ($sourceFull.Equals($ancestor,[StringComparison]::OrdinalIgnoreCase)) {
            if ($null -ne $SkippedReparsePoints) { $SkippedReparsePoints.Add($Source) }
            Write-Warning "Reparse point cycle detected; skipped: $Source"
            return $true
        }
    }
    $nextAncestors = @($AncestorTargets) + @($sourceFull)

    if (-not (Test-Path -LiteralPath $Target)) { [void][System.IO.Directory]::CreateDirectory($Target) }
    $excludeSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $ExcludeTopLevel) { if (-not [string]::IsNullOrWhiteSpace($entry)) { [void]$excludeSet.Add($entry) } }

    foreach ($item in (Get-ChildItem -LiteralPath $Source -Force -ErrorAction Stop)) {
        if ($Depth -eq 0 -and $excludeSet.Contains($item.Name)) { continue }
        $dest = Join-Path $Target $item.Name

        if ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
            $info = Get-ReparsePointInfo -Path $item.FullName
            if ($ReparsePointMode -eq 'Skip' -or -not $info.Supported -or $info.Kind -eq 'MountPoint') {
                if ($null -ne $SkippedReparsePoints) { $SkippedReparsePoints.Add($item.FullName) }
                Write-Verbose "Skipping reparse point ($($info.Kind), $($info.Tag)): $($item.FullName)"
                continue
            }

            if ($info.IsCloud) {
                if ($item.PSIsContainer) {
                    [void](Copy-BackupDirectory -Source $item.FullName -Target $dest -SkippedReparsePoints $SkippedReparsePoints -FollowedReparsePoints $FollowedReparsePoints -ReparsePointMode $ReparsePointMode -DestinationRoot $DestinationRoot -SourceRoot $SourceRoot -AncestorTargets $nextAncestors -Depth ($Depth + 1))
                } else {
                    if ($null -ne $FollowedReparsePoints) { $FollowedReparsePoints.Add([PSCustomObject]@{ LinkPath=$item.FullName; TargetPath=$info.TargetPath; Type=$info.Kind; Tag=$info.Tag; SourceRoot=$SourceRoot; Result='Pending' }) }
                    Copy-Item -LiteralPath $item.FullName -Destination $dest -Force -ErrorAction Stop
                }
                continue
            }

            $targetPath = $info.TargetPath
            $targetAttributes = $null
            if (-not [string]::IsNullOrWhiteSpace($targetPath)) {
                $targetAttributes = Get-PathAttributesOrNull -Path $targetPath
            }
            if ([string]::IsNullOrWhiteSpace($targetPath) -or $null -eq $targetAttributes) {
                if ($null -ne $SkippedReparsePoints) { $SkippedReparsePoints.Add($item.FullName) }
                Write-Warning "Could not resolve reparse point target; skipped: $($item.FullName)"
                continue
            }
            if ($DestinationRoot -and (Test-PathOverlap -PathA $targetPath -PathB $DestinationRoot)) {
                throw "Reparse point target overlaps backup destination: '$($item.FullName)' -> '$targetPath'."
            }
            $cycle = $false
            foreach ($ancestor in $nextAncestors) {
                if ([System.IO.Path]::GetFullPath($targetPath).Equals($ancestor,[StringComparison]::OrdinalIgnoreCase)) { $cycle = $true; break }
            }
            if ($cycle) {
                if ($null -ne $SkippedReparsePoints) { $SkippedReparsePoints.Add($item.FullName) }
                Write-Warning "Reparse point cycle detected; skipped: '$($item.FullName)' -> '$targetPath'."
                continue
            }
            if ($null -ne $FollowedReparsePoints) { $FollowedReparsePoints.Add([PSCustomObject]@{ LinkPath=$item.FullName; TargetPath=$targetPath; Type=$info.Kind; Tag=$info.Tag; SourceRoot=$SourceRoot; Result='Pending' }) }
            if ($info.IsDirectory) {
                [void](Copy-BackupDirectory -Source $targetPath -Target $dest -SkippedReparsePoints $SkippedReparsePoints -FollowedReparsePoints $FollowedReparsePoints -ReparsePointMode $ReparsePointMode -DestinationRoot $DestinationRoot -SourceRoot $SourceRoot -AncestorTargets $nextAncestors -Depth ($Depth + 1))
            } else {
                Copy-Item -LiteralPath $targetPath -Destination $dest -Force -ErrorAction Stop
            }
            continue
        }

        if ($item.PSIsContainer) {
            [void](Copy-BackupDirectory -Source $item.FullName -Target $dest -SkippedReparsePoints $SkippedReparsePoints -FollowedReparsePoints $FollowedReparsePoints -ReparsePointMode $ReparsePointMode -DestinationRoot $DestinationRoot -SourceRoot $SourceRoot -AncestorTargets $nextAncestors -Depth ($Depth + 1))
        } else {
            Copy-Item -LiteralPath $item.FullName -Destination $dest -Force -ErrorAction Stop
        }
    }
    if ($Depth -eq 0) { Set-FollowedReparsePointResult -Items $FollowedReparsePoints -SourceRoot $SourceRoot -Result 'Copied' }
    return $true
}

function Get-TreeSize {
    <# Estimates bytes using the same supported-link policy as the copy. #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string[]]$ExcludeTopLevel = @(),
        [string]$ReparsePointMode = 'Skip',
        [string[]]$AncestorTargets = @(),
        [string]$DestinationRoot,
        [int]$Depth = 0
    )
    if ($Depth -gt 64) { return [long]0 }
    $rootItem = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
    if ($rootItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
        $rootInfo = Get-ReparsePointInfo -Path $Path
        if ($ReparsePointMode -eq 'Skip' -or -not $rootInfo.Supported -or $rootInfo.Kind -eq 'MountPoint') { return [long]0 }
        if (-not $rootInfo.IsCloud) { $Path = $rootInfo.TargetPath }
    }
    $full = [System.IO.Path]::GetFullPath($Path)
    if ($DestinationRoot -and (Test-PathOverlap -PathA $full -PathB $DestinationRoot)) { throw "Source path overlaps backup destination: '$full'." }
    foreach ($ancestor in $AncestorTargets) { if ($full.Equals($ancestor,[StringComparison]::OrdinalIgnoreCase)) { return [long]0 } }
    $nextAncestors = @($AncestorTargets) + @($full)
    $excludeSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $ExcludeTopLevel) { if (-not [string]::IsNullOrWhiteSpace($entry)) { [void]$excludeSet.Add($entry) } }
    [long]$total = 0
    foreach ($item in (Get-ChildItem -LiteralPath $Path -Force -ErrorAction Stop)) {
        if ($Depth -eq 0 -and $excludeSet.Contains($item.Name)) { continue }
        if ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
            $info = Get-ReparsePointInfo -Path $item.FullName
            if ($ReparsePointMode -eq 'Skip' -or -not $info.Supported -or $info.Kind -eq 'MountPoint') { continue }
            if ($info.IsCloud) {
                if ($item.PSIsContainer) { $total += Get-TreeSize -Path $item.FullName -ReparsePointMode $ReparsePointMode -AncestorTargets $nextAncestors -DestinationRoot $DestinationRoot -Depth ($Depth + 1) }
                else { $total += [long]$item.Length }
            } else {
                $target = $info.TargetPath
                $targetAttributes = $null
                if (-not [string]::IsNullOrWhiteSpace($target)) {
                    $targetAttributes = Get-PathAttributesOrNull -Path $target
                }
                if ([string]::IsNullOrWhiteSpace($target) -or $null -eq $targetAttributes) { continue }
                if ($DestinationRoot -and (Test-PathOverlap -PathA $target -PathB $DestinationRoot)) { throw "Reparse point target overlaps backup destination: '$target'." }
                $cycle = $false
                foreach ($ancestor in $nextAncestors) { if ([System.IO.Path]::GetFullPath($target).Equals($ancestor,[StringComparison]::OrdinalIgnoreCase)) { $cycle = $true; break } }
                if ($cycle) { continue }
                if ($info.IsDirectory) { $total += Get-TreeSize -Path $target -ReparsePointMode $ReparsePointMode -AncestorTargets $nextAncestors -DestinationRoot $DestinationRoot -Depth ($Depth + 1) }
                else { $total += [long](Get-Item -LiteralPath $target -Force -ErrorAction Stop).Length }
            }
        } elseif ($item.PSIsContainer) {
            $total += Get-TreeSize -Path $item.FullName -ReparsePointMode $ReparsePointMode -AncestorTargets $nextAncestors -DestinationRoot $DestinationRoot -Depth ($Depth + 1)
        } else { $total += [long]$item.Length }
    }
    return $total
}

function Get-WmpBlockers {
    <#
    .SYNOPSIS
        Returns the WMP-related processes and services currently
        holding the library open.

    .DESCRIPTION
        Each returned object has Name, Kind ('Process' or 'Service'),
        and ProcessId (the PID for process entries, $null for service
        entries). Used both to refuse the run when -ForceCloseWmp was
        not supplied and to perform the actual stop when it was.

        Process entries are returned per running instance, so two
        wmplayer.exe processes produce two entries with different
        ProcessIds.
    #>
    $list = [System.Collections.Generic.List[object]]::new()

    foreach ($proc in @(Get-Process -Name wmplayer -ErrorAction SilentlyContinue)) {
        $list.Add([PSCustomObject]@{
            Name      = 'wmplayer'
            Kind      = 'Process'
            ProcessId = $proc.Id
        })
    }
    foreach ($proc in @(Get-Process -Name wmpnetwk -ErrorAction SilentlyContinue)) {
        $list.Add([PSCustomObject]@{
            Name      = 'wmpnetwk'
            Kind      = 'Process'
            ProcessId = $proc.Id
        })
    }

    $wmpNetworkService = Get-Service -Name WMPNetworkSvc -ErrorAction SilentlyContinue
    if ($wmpNetworkService -and $wmpNetworkService.Status -ne 'Stopped') {
        $list.Add([PSCustomObject]@{
            Name      = 'WMPNetworkSvc'
            Kind      = 'Service'
            ProcessId = $null
        })
    }

    return $list
}

function Stop-WmpBlockersSafely {
    <#
    .SYNOPSIS
        Stops a newly detected set of WMP blockers, respecting the
        per-user ownership rule for wmplayer.exe.
    #>
    param(
        [Parameter(Mandatory)]
        [object[]]$Blockers
    )

    $currentSid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $errors = [System.Collections.Generic.List[string]]::new()

    foreach ($blocker in $Blockers) {
        if ($blocker.Kind -eq 'Service') {
            try {
                Stop-Service -Name $blocker.Name -Force -ErrorAction Stop
            }
            catch {
                $svc = Get-Service -Name $blocker.Name -ErrorAction SilentlyContinue
                if ($svc -and $svc.Status -ne 'Stopped') {
                    $errors.Add("Could not stop service '$($blocker.Name)': $($_.Exception.Message)")
                }
            }
            continue
        }

        if ($blocker.Name -eq 'wmplayer') {
            $ownerSid = $null
            try {
                $cimProc = Get-CimInstance -ClassName Win32_Process `
                    -Filter "ProcessId=$($blocker.ProcessId)" -ErrorAction Stop
                if ($cimProc) {
                    $owner = Invoke-CimMethod -InputObject $cimProc `
                        -MethodName GetOwnerSid -ErrorAction Stop
                    if ($owner -and $owner.ReturnValue -eq 0) {
                        $ownerSid = [string]$owner.Sid
                    }
                }
            }
            catch {
                $errors.Add("Could not determine owner of wmplayer PID $($blocker.ProcessId): $($_.Exception.Message)")
                continue
            }

            if ([string]::IsNullOrWhiteSpace($ownerSid)) {
                $errors.Add("Could not determine owner SID of wmplayer PID $($blocker.ProcessId); process was not stopped.")
                continue
            }
            if ($ownerSid -ne $currentSid) {
                $errors.Add("wmplayer PID $($blocker.ProcessId) belongs to another user (SID $ownerSid); process was not stopped.")
                continue
            }
        }

        try {
            Stop-Process -Id $blocker.ProcessId -Force -ErrorAction Stop
        }
        catch {
            if (Get-Process -Id $blocker.ProcessId -ErrorAction SilentlyContinue) {
                $errors.Add("Could not stop '$($blocker.Name)' PID $($blocker.ProcessId): $($_.Exception.Message)")
            }
        }
    }

    if ($errors.Count -gt 0) {
        throw ("Could not stop newly detected WMP resources:`n - " + ($errors -join "`n - "))
    }

    $deadline = [DateTime]::UtcNow.AddSeconds(15)
    do {
        $remaining = @(Get-WmpBlockers)
        if ($remaining.Count -eq 0) {
            return
        }
        Start-Sleep -Milliseconds 500
    } while ([DateTime]::UtcNow -lt $deadline)

    $names = @($remaining | ForEach-Object {
        if ($_.Kind -eq 'Process') { "$($_.Name) (PID $($_.ProcessId))" } else { $_.Name }
    }) -join ', '
    throw "New WMP blockers did not stop within 15 seconds: $names"
}

function Write-JsonFile {
    <#
    .SYNOPSIS
        Serializes an object to JSON and writes it to a file as UTF-8
        without BOM.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path,

        [Parameter(Mandatory)]
        [object]$InputObject,

        [int]$Depth = 100
    )

    $json = ConvertTo-Json -InputObject $InputObject -Depth $Depth

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $json, $utf8NoBom)
}

# ----------------------------------------------------------------------
# Platform check (always, both modes)
# ----------------------------------------------------------------------

if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'This script can only run on Windows.'
}

# ----------------------------------------------------------------------
# Verify mode (-VerifyBackup): read-only consistency check.
#
# Runs before the STA check, WMP checks, and source discovery:
# verification is read-only, does not touch WMP, and does not need
# Windows Media Player to be installed or configured.
# ----------------------------------------------------------------------

if ($VerifyBackup) {
    # Reject backup-only parameters. They do not make sense in verify
    # mode and accepting them silently would be confusing.
    $backupOnlyParams = @('Force', 'SkipArtCache', 'SkipTranscodedFilesCache', 'OnFailure', 'ForceCloseWmp')
    $invalidParams = @()
    if ($PSBoundParameters.ContainsKey('ReparsePointMode')) { $invalidParams += '-ReparsePointMode' }

    foreach ($paramName in $backupOnlyParams) {
        if ($PSBoundParameters.ContainsKey($paramName)) {
            $invalidParams += "-$paramName"
        }
    }

    if ($invalidParams.Count -gt 0) {
        throw ("Parameters $($invalidParams -join ', ') are not valid with -VerifyBackup. " +
            'Verify mode is read-only; use only -Destination and -VerifyBackup.')
    }

    # Normalize destination path.
    if (-not [System.IO.Path]::IsPathRooted($Destination)) {
        $Destination = Join-Path $PWD $Destination
    }
    $Destination = [System.IO.Path]::GetFullPath($Destination)

    # Preserve the root separator: TrimEnd on "C:\" would produce "C:",
    # a drive-relative path (relative to the current directory of drive
    # C). Only trim when there is more than the root, so "C:\" stays
    # "C:\" and "C:\foo\" becomes "C:\foo".
    $verifyRoot = [System.IO.Path]::GetPathRoot($Destination)
    if ($Destination.Length -gt $verifyRoot.Length) {
        $Destination = $Destination.TrimEnd('\', '/')
    }

    # Inspect the path for links before Get-Item or any provider access
    # that could resolve the destination through a reparse point.
    $destinationLink = Get-ReparsePointInPath -Path $Destination
    if ($destinationLink) {
        throw "Verify destination contains a reparse point in its path: $destinationLink"
    }

    $verifyDestinationAttributes = Get-PathAttributesOrNull -Path $Destination
    if ($null -eq $verifyDestinationAttributes) {
        throw "Verify destination not found: $Destination"
    }
    $verifyDestinationItem = Get-Item -LiteralPath $Destination -Force -ErrorAction Stop
    if (-not $verifyDestinationItem.PSIsContainer) {
        throw "Verify destination is not a directory: $Destination"
    }

    $verifyErrors = [System.Collections.Generic.List[string]]::new()

    $manifestPath = Join-Path $Destination 'manifest.json'
    $manifestLink = Get-ReparsePointInPath -Path $manifestPath
    if ($manifestLink) {
        throw "manifest.json is reached through a reparse point: $manifestLink"
    }
    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) {
        throw "manifest.json not found in destination: $manifestPath"
    }
    $manifestItem = Get-Item -LiteralPath $manifestPath -Force -ErrorAction Stop
    if ($manifestItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
        throw "manifest.json must not be a reparse point: $manifestPath"
    }

    try {
        $manifestRaw = [System.IO.File]::ReadAllText($manifestPath, [System.Text.Encoding]::UTF8)
        $manifest = $manifestRaw | ConvertFrom-Json
    }
    catch {
        throw "Could not parse manifest.json: $($_.Exception.Message)"
    }

    if ($null -eq $manifest -or
        $manifest -is [array] -or
        $manifest -isnot [System.Management.Automation.PSCustomObject]) {
        throw 'manifest.json root must be a JSON object.'
    }

    # ------------------------------------------------------------------
    # Validate the manifest structure before processing its contents.
    #
    # manifest.json is external input. Every field the script relies on
    # is checked explicitly: missing or malformed values are reported
    # as errors and the associated entries are skipped rather than
    # being silently coerced to 0 or an empty string.
    # ------------------------------------------------------------------

    # SchemaVersion: required, must be 1.
    if ($null -eq $manifest.PSObject.Properties['SchemaVersion'] -or
        $null -eq $manifest.SchemaVersion) {
        $verifyErrors.Add('manifest.json does not contain a usable SchemaVersion field.')
    }
    else {
        $schemaVersionResult = Get-StrictJsonInteger -Value $manifest.SchemaVersion
        $schemaVersionValue = $null
        if ($schemaVersionResult.Valid) {
            $schemaVersionValue = $schemaVersionResult.Value
        }
        else {
            $verifyErrors.Add("manifest.json has invalid SchemaVersion: $($manifest.SchemaVersion). Expected an integer.")
        }
        if ($null -ne $schemaVersionValue -and $schemaVersionValue -ne 1) {
            $verifyErrors.Add("manifest.json has unsupported SchemaVersion: $schemaVersionValue. Expected 1.")
        }
    }

    # Status: required, must be one of the known values. A Failed
    # manifest means the backup did not complete successfully and
    # therefore fails verification on its own.
    $manifestStatus = $null
    if ($null -eq $manifest.PSObject.Properties['Status'] -or
        $null -eq $manifest.Status) {
        $verifyErrors.Add('manifest.json does not contain a usable Status field.')
    }
    elseif ($manifest.Status -isnot [string]) {
        $verifyErrors.Add('manifest.json Status must be a string.')
    }
    else {
        $manifestStatus = $manifest.Status
        if ($manifestStatus -ne 'Completed' -and
            $manifestStatus -ne 'CompletedWithWarnings' -and
            $manifestStatus -ne 'Failed') {
            $verifyErrors.Add("manifest.json has invalid Status: '$manifestStatus'. Expected Completed, CompletedWithWarnings, or Failed.")
        }
        elseif ($manifestStatus -eq 'Failed') {
            $verifyErrors.Add('manifest.json reports Status=Failed; the backup did not complete successfully.')
        }
    }

    # Files: required, must be an array.
    $fileList = @()
    if ($null -eq $manifest.PSObject.Properties['Files'] -or
        $null -eq $manifest.Files) {
        $verifyErrors.Add('manifest.json does not contain a usable Files array.')
    }
    elseif ($manifest.Files -isnot [array]) {
        $verifyErrors.Add('manifest.json Files is not an array.')
    }
    else {
        $fileList = @($manifest.Files)
    }

    # FileCount: required, non-negative integer, must match Files.Count.
    $fileCountValue = $null
    if ($null -eq $manifest.PSObject.Properties['FileCount'] -or
        $null -eq $manifest.FileCount) {
        $verifyErrors.Add('manifest.json does not contain a usable FileCount field.')
    }
    else {
        $fileCountResult = Get-StrictJsonInteger -Value $manifest.FileCount
        if ($fileCountResult.Valid) {
            $fileCountValue = $fileCountResult.Value
        }
        else {
            $verifyErrors.Add("manifest.json has invalid FileCount: $($manifest.FileCount). Expected a non-negative integer.")
        }
        if ($null -ne $fileCountValue -and $fileCountValue -lt 0) {
            $verifyErrors.Add("manifest.json has negative FileCount: $fileCountValue.")
            $fileCountValue = $null
        }
    }

    if ($null -ne $fileCountValue -and $fileCountValue -ne $fileList.Count) {
        $verifyErrors.Add("manifest.FileCount ($fileCountValue) does not match Files.Count ($($fileList.Count)).")
    }

    # ------------------------------------------------------------------
    # Per-entry validation and hash verification.
    # ------------------------------------------------------------------

    $verifiedCount = 0
    $mismatchCount = 0
    $missingCount = 0
    $extraCount = 0

    $listedPaths = [System.Collections.Generic.HashSet[string]]::new(
        [StringComparer]::OrdinalIgnoreCase
    )

    $destinationPrefix = $Destination.TrimEnd('\', '/') +
        [System.IO.Path]::DirectorySeparatorChar

    foreach ($entry in $fileList) {
        if ($null -eq $entry -or
            $entry -is [array] -or
            $entry -isnot [System.Management.Automation.PSCustomObject]) {
            $verifyErrors.Add('manifest.json contains a Files entry that is not a JSON object.')
            continue
        }

        # Path: must be a non-empty relative string.
        if ($null -eq $entry.PSObject.Properties['Path'] -or
            $entry.Path -isnot [string] -or
            [string]::IsNullOrWhiteSpace($entry.Path)) {
            $verifyErrors.Add('manifest.json contains an entry with an empty Path.')
            continue
        }

        $relPath = [string]$entry.Path

        # Manifest paths must be relative, canonical Windows paths.
        # Reject alternate data streams, traversal segments, invalid
        # names, and ambiguous trailing dots/spaces before normalization.
        if ([System.IO.Path]::IsPathRooted($relPath) -or $relPath.Contains(':') -or
            $relPath.StartsWith('\') -or $relPath.StartsWith('/') -or
            $relPath.EndsWith('\') -or $relPath.EndsWith('/') -or
            $relPath.Contains('\\') -or $relPath.Contains('//')) {
            $verifyErrors.Add("Rooted paths and alternate data streams are not allowed in manifest: $relPath")
            continue
        }

        $segments = @($relPath -split '[\\/]')
        $invalidSegment = $false
        foreach ($segment in $segments) {
            if ([string]::IsNullOrEmpty($segment) -or $segment -eq '.' -or $segment -eq '..' -or
                $segment.EndsWith('.') -or $segment.EndsWith(' ') -or
                $segment.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0) {
                $invalidSegment = $true
                break
            }
            # Win32 reserves DOS device names even when followed by an
            # extension. Trim spaces/dots from the basename before the
            # first extension separator, and include the superscript
            # ¹/²/³ aliases recognized by Windows for COM/LPT devices.
            $deviceBase = (($segment -split '\.')[0]).TrimEnd(' ', '.')
            if ($deviceBase -match '^(?i:CON|PRN|AUX|NUL|CLOCK\$|CONIN\$|CONOUT\$|COM[1-9¹²³]|LPT[1-9¹²³])$') {
                $invalidSegment = $true
                break
            }
        }
        if ($invalidSegment) {
            $verifyErrors.Add("Invalid or non-canonical Windows path in manifest: $relPath")
            continue
        }

        try {
            $fullPath = [System.IO.Path]::GetFullPath((Join-Path $Destination $relPath))
        }
        catch {
            $verifyErrors.Add("Invalid path in manifest '$relPath': $($_.Exception.Message)")
            continue
        }

        if (-not $fullPath.StartsWith($destinationPrefix, [StringComparison]::OrdinalIgnoreCase)) {
            $verifyErrors.Add("Path escapes backup directory: $relPath")
            continue
        }

        $canonicalRelativePath = $fullPath.Substring($destinationPrefix.Length).Replace('/', '\')
        if ($canonicalRelativePath -eq 'manifest.json' -or $canonicalRelativePath -eq 'status.json') {
            $verifyErrors.Add("manifest.json and status.json must not appear in Files: $relPath")
            continue
        }

        # Duplicate detection uses the normalized canonical path, not
        # the spelling supplied by the untrusted manifest.
        if (-not $listedPaths.Add($canonicalRelativePath)) {
            $verifyErrors.Add("Duplicate canonical path in manifest: $relPath")
            continue
        }

        # Length: required, non-negative integer. Missing or null
        # Length must not be coerced to 0 silently.
        if ($null -eq $entry.PSObject.Properties['Length'] -or
            $null -eq $entry.Length) {
            $verifyErrors.Add("manifest.json entry '$relPath' has no usable Length field.")
            continue
        }

        $lengthResult = Get-StrictJsonInteger -Value $entry.Length
        if (-not $lengthResult.Valid) {
            $verifyErrors.Add("manifest.json entry '$relPath' has invalid Length: $($entry.Length). Expected a non-negative integer.")
            continue
        }
        $expectedLength = $lengthResult.Value

        if ($expectedLength -lt 0) {
            $verifyErrors.Add("manifest.json entry '$relPath' has negative Length: $expectedLength.")
            continue
        }

        # SHA256: required, exactly 64 hexadecimal characters.
        if ($null -eq $entry.PSObject.Properties['SHA256'] -or
            $entry.SHA256 -isnot [string]) {
            $verifyErrors.Add("manifest.json entry '$relPath' has no usable SHA256 field.")
            continue
        }

        $expectedHash = ([string]$entry.SHA256).ToLowerInvariant()
        if ($expectedHash -notmatch '^[0-9a-f]{64}$') {
            $verifyErrors.Add("manifest.json entry '$relPath' has invalid SHA256: '$($entry.SHA256)'. Expected 64 hexadecimal characters.")
            continue
        }

        # Inspect the path before Test-Path/Get-FileHash can resolve a
        # symbolic link to an object outside the backup tree.
        try {
            $linkInPath = Get-ReparsePointInPath -Path $fullPath
        }
        catch {
            $verifyErrors.Add("Could not safely inspect path for '$relPath': $($_.Exception.Message)")
            continue
        }
        if ($linkInPath) {
            $verifyErrors.Add("Reparse point in path; file was not read: $relPath ($linkInPath)")
            continue
        }

        # File existence and hash verification.
        if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
            $missingCount++
            $verifyErrors.Add("Missing file: $relPath")
            continue
        }

        try {
            $fileItem = Get-Item -LiteralPath $fullPath -Force -ErrorAction Stop
            if ($fileItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                $verifyErrors.Add("Reparse point is not allowed in backup: $relPath")
                continue
            }
            $actualLength = $fileItem.Length
            $actualHash = (Get-FileHash -LiteralPath $fullPath -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
        }
        catch {
            $verifyErrors.Add("Could not read '$relPath': $($_.Exception.Message)")
            continue
        }

        $fileMatches = $true

        if ($actualLength -ne $expectedLength) {
            $mismatchCount++
            $fileMatches = $false
            $verifyErrors.Add("Length mismatch: $relPath (expected $expectedLength, actual $actualLength)")
        }

        if ($actualHash -ne $expectedHash) {
            $mismatchCount++
            $fileMatches = $false
            $verifyErrors.Add("Hash mismatch: $relPath (expected $expectedHash, actual $actualHash)")
        }

        if ($fileMatches) {
            $verifiedCount++
        }
    }

    # Extra files: any file in destination not listed in manifest and
    # not the two by-design non-hashed files (manifest.json, status.json).
    try {
        $treeInventory = Get-TreeFilesWithoutFollowingReparsePoints -Path $Destination
        foreach ($linkPath in $treeInventory.ReparsePoints) {
            $linkRelative = $linkPath.Substring($Destination.Length).TrimStart([char[]]@('\', '/'))
            $verifyErrors.Add("Reparse point found in backup tree; it was not followed: $linkRelative")
        }
        $actualFiles = @($treeInventory.Files)
    }
    catch {
        $verifyErrors.Add("Could not safely enumerate destination: $($_.Exception.Message)")
        $actualFiles = @()
    }

    foreach ($file in $actualFiles) {
        $relPath = $file.FullName.Substring($Destination.Length).TrimStart([char[]]@('\', '/'))
        $relPath = $relPath.Replace('/', '\')
        $relLower = $relPath.ToLowerInvariant()
        if ($relLower -eq 'manifest.json' -or $relLower -eq 'status.json') {
            continue
        }
        if (-not $listedPaths.Contains($relPath)) {
            $extraCount++
            $verifyErrors.Add("Extra file not in manifest: $relPath")
        }
    }

    # status.json consistency
    $statusPath = Join-Path $Destination 'status.json'
    $statusObj = $null

    $statusLink = $null
    try {
        $statusLink = Get-ReparsePointInPath -Path $statusPath
    }
    catch {
        $statusLink = '<inspection failed>'
        $verifyErrors.Add("Could not safely inspect status.json path: $($_.Exception.Message)")
    }
    if ($statusLink -and $statusLink -ne '<inspection failed>') {
        $verifyErrors.Add("status.json is reached through a reparse point: $statusLink")
    }

    $statusExists = $false
    if (-not $statusLink) {
        try {
            $statusExists = Test-Path -LiteralPath $statusPath -PathType Leaf
        }
        catch {
            $statusLink = '<inspection failed>'
            $verifyErrors.Add("Could not inspect status.json: $($_.Exception.Message)")
        }
    }

    if (-not $statusLink -and $statusExists) {
        try {
            $statusItem = Get-Item -LiteralPath $statusPath -Force -ErrorAction Stop
            if ($statusItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                throw 'status.json must not be a reparse point.'
            }

            $statusRaw = [System.IO.File]::ReadAllText($statusPath, [System.Text.Encoding]::UTF8)
            $statusObj = $statusRaw | ConvertFrom-Json
            if ($null -eq $statusObj -or $statusObj -is [array] -or
                $statusObj -isnot [System.Management.Automation.PSCustomObject]) {
                throw 'status.json root must be a JSON object.'
            }

            if ($null -eq $statusObj.PSObject.Properties['SchemaVersion'] -or
                $null -eq $statusObj.SchemaVersion) {
                $verifyErrors.Add('status.json does not contain SchemaVersion.')
            }
            else {
                $statusSchema = Get-StrictJsonInteger -Value $statusObj.SchemaVersion
                if (-not $statusSchema.Valid -or $statusSchema.Value -ne 1) {
                    $verifyErrors.Add('status.json has invalid or unsupported SchemaVersion; expected integer 1.')
                }
            }

            if ($null -eq $statusObj.PSObject.Properties['ManifestWritten'] -or
                $statusObj.ManifestWritten -isnot [bool] -or
                -not $statusObj.ManifestWritten) {
                $verifyErrors.Add('status.json ManifestWritten must be the Boolean true.')
            }

            if ($null -eq $statusObj.PSObject.Properties['Status'] -or
                $statusObj.Status -isnot [string]) {
                $verifyErrors.Add('status.json does not contain a string Status field.')
            }
            elseif ($statusObj.Status -ne 'Completed' -and
                    $statusObj.Status -ne 'CompletedWithWarnings') {
                $verifyErrors.Add("status.json reports Status=$($statusObj.Status); the backup did not complete successfully.")
            }
        }
        catch {
            $verifyErrors.Add("Could not validate status.json: $($_.Exception.Message)")
        }
    }
    elseif (-not $statusLink) {
        $verifyErrors.Add('status.json not found in destination.')
    }

    # Cross-check Status between manifest and status.json. Only
    # performed when both sides have a Status value; missing values
    # have already been reported above.
    if ($null -ne $manifestStatus -and
        $null -ne $statusObj -and
        $null -ne $statusObj.PSObject.Properties['Status'] -and
        $null -ne $statusObj.Status) {
        $statusStatusValue = [string]$statusObj.Status
        if ($manifestStatus -ne $statusStatusValue) {
            $verifyErrors.Add("Status mismatch: manifest.json has '$manifestStatus', status.json has '$statusStatusValue'.")
        }
    }

    # Report
    Write-Host ''
    Write-Host 'Verify summary:' -ForegroundColor Cyan
    Write-Host "  Files listed in manifest: $($fileList.Count)"
    Write-Host "  Verified (hash OK): $verifiedCount"
    Write-Host "  Missing: $missingCount"
    Write-Host "  Mismatched: $mismatchCount"
    Write-Host "  Extra: $extraCount"
    Write-Host "  Errors: $($verifyErrors.Count)"

    if ($verifyErrors.Count -gt 0) {
        Write-Host ''
        Write-Host 'Verification errors:' -ForegroundColor Red
        foreach ($err in $verifyErrors) {
            Write-Host "  - $err" -ForegroundColor Red
        }
    }

    $isDotSourced = $MyInvocation.InvocationName -eq '.'

    if ($verifyErrors.Count -gt 0) {
        if ($isDotSourced) {
            throw "Backup verification failed with $($verifyErrors.Count) error(s)."
        }
        else {
            exit 1
        }
    }

    Write-Host ''
    Write-Host 'Backup verified successfully.' -ForegroundColor Green

    if ($isDotSourced) {
        return
    }
    exit 0
}

# ----------------------------------------------------------------------
# Backup mode: STA check, environment validation, and the rest.
# ----------------------------------------------------------------------

# WMPlayer.OCX is an STA COM object; MTA hosts are unsupported.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'This script must run in an STA host (powershell.exe -STA, or the ISE).'
}

if ([string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) {
    throw 'LOCALAPPDATA is not defined for the current user.'
}

if (-not [System.IO.Path]::IsPathRooted($Destination)) {
    $Destination = Join-Path $PWD $Destination
}

# Normalize to a full path, but do NOT trim the trailing separator yet.
# The root check below must see the un-trimmed path: trimming turns
# "C:\" into "C:" (a drive-relative path), on which GetPathRoot no
# longer reliably identifies a filesystem root.
$destFullPath = [System.IO.Path]::GetFullPath($Destination)

# Reject filesystem roots before any trimming. Both sides are trimmed
# only for the comparison so trailing separators do not affect the
# result, but GetPathRoot itself is called on the un-trimmed path.
$destRoot = [System.IO.Path]::GetPathRoot($destFullPath)
if (-not [string]::IsNullOrEmpty($destRoot)) {
    $destNoSep = $destFullPath.TrimEnd('\', '/')
    $destRootNoSep = $destRoot.TrimEnd('\', '/')
    if ($destNoSep.Equals($destRootNoSep, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Destination must not be a filesystem root: $Destination"
    }
}

# Safe to trim now: all downstream code expects paths without a
# trailing separator.
$destFullPath = $destFullPath.TrimEnd('\', '/')
$Destination = $destFullPath

# With -Force, also refuse to wipe well-known system locations. The
# ShouldProcess prompt already shows the path, but this guards against
# typos that would otherwise destroy the profile or the OS install.
if ($Force) {
    $protectedPaths = @(
        [Environment]::GetFolderPath('UserProfile'),
        [Environment]::GetFolderPath('Windows'),
        [Environment]::GetFolderPath('ProgramFiles'),
        [Environment]::GetFolderPath('ProgramFilesX86'),
        [Environment]::GetFolderPath('CommonApplicationData')
    )

    foreach ($protect in $protectedPaths) {
        if ([string]::IsNullOrWhiteSpace($protect)) {
            continue
        }
        $protectNormalized = [System.IO.Path]::GetFullPath($protect).TrimEnd('\', '/')
        if ($Destination.Equals($protectNormalized, [StringComparison]::OrdinalIgnoreCase)) {
            throw "Refusing to use -Force with protected path: $Destination"
        }
    }
}

# Check every existing component of the destination path for reparse
# points. A reparse point in a parent directory could redirect writes
# to an unexpected location, so destination paths remain strict even
# though supported links may be followed in source trees when the user
# explicitly selects -ReparsePointMode CopyTarget.
$destinationReparse = Get-ReparsePointInPath -Path $Destination

if ($destinationReparse) {
    if ($destinationReparse.Equals($Destination, [StringComparison]::OrdinalIgnoreCase)) {
        throw ("Destination is a reparse point (symlink or junction): $Destination. " +
            'The script deliberately refuses to write through reparse points in the destination path, ' +
            'with or without -Force. ' +
            'Remove the link manually and rerun, or choose a different destination.')
    }
    throw ("Destination path contains a reparse point at '$destinationReparse' " +
        "(destination: $Destination). The write could go through a link to an unexpected location, " +
        'so the script refuses to proceed. Resolve the link or choose a different destination.')
}

$destinationAttributes = Get-PathAttributesOrNull -Path $Destination
$destinationAlreadyExists = $null -ne $destinationAttributes

if ($destinationAlreadyExists) {
    $destinationItem = Get-Item -LiteralPath $Destination -Force -ErrorAction Stop
    if (-not $destinationItem.PSIsContainer) {
        throw "Destination exists but is not a directory: $Destination"
    }
}

if ($destinationAlreadyExists -and -not $Force) {
    throw "Destination already exists: $Destination. Use -Force to replace it."
}

# ----------------------------------------------------------------------
# Discover all source directories up front (database + playlists).
# ----------------------------------------------------------------------

$databaseSource = Join-Path $env:LOCALAPPDATA 'Microsoft\Media Player'
$databaseTarget = Join-Path $Destination 'Database\Microsoft Media Player'

# The WMP database directory is a required source. Fail early so the
# error surfaces before any destructive action (such as -Force removing
# an existing backup) instead of after the destination has been touched.
$databaseSourceAttributes = Get-PathAttributesOrNull -Path $databaseSource
if ($null -eq $databaseSourceAttributes) {
    throw "WMP database directory not found: $databaseSource. Start Windows Media Player at least once to create it, or verify your user profile."
}
$databaseSourceItem = Get-Item -LiteralPath $databaseSource -Force -ErrorAction Stop
if (-not $databaseSourceItem.PSIsContainer) {
    throw "WMP database source exists but is not a directory: $databaseSource"
}

$musicDirectory = [Environment]::GetFolderPath('MyMusic')
$playlistSources = @()

if (-not [string]::IsNullOrWhiteSpace($musicDirectory)) {
    $playlistSources += Join-Path $musicDirectory 'Playlists'
    $playlistSources += Join-Path $musicDirectory 'My Playlists'
}

$playlistSources += Join-Path $env:USERPROFILE 'My Music\My Playlists'
$playlistSources = @($playlistSources | Select-Object -Unique)

# Resolve existing source paths through supported reparse points when
# CopyTarget is selected. In Skip mode, playlist roots behind links are
# omitted and recorded; the required database source cannot be omitted.
# Both lexical and resolved paths are checked against Destination before
# any writes. Non-existing playlist paths are still checked lexically.
#
# Then check for overlap between destination and each source:
# equal, destination inside source, or source inside destination.
# The third case is critical with -Force: a destination that contains
# a source would wipe that source when the existing destination is
# deleted.
$destFull = $Destination
$skippedReparsePoints = [System.Collections.Generic.List[string]]::new()
$followedReparsePoints = [System.Collections.Generic.List[object]]::new()
$resolvedPlaylistSources = [System.Collections.Generic.List[string]]::new()

foreach ($source in @($databaseSource) + $playlistSources) {
    if ([string]::IsNullOrWhiteSpace($source)) { continue }
    $isDatabaseSource = $source.Equals($databaseSource, [StringComparison]::OrdinalIgnoreCase)
    $sourceFull = [System.IO.Path]::GetFullPath($source).TrimEnd('\', '/')
    $skipSourceRoot = $false

    $sourceAttributes = Get-PathAttributesOrNull -Path $source
    if ($null -ne $sourceAttributes) {
        $sourceItem = Get-Item -LiteralPath $source -Force -ErrorAction Stop
        if (-not $sourceItem.PSIsContainer) {
            if ($isDatabaseSource) { throw "WMP database source is not a directory: $source" }
            throw "Playlist source exists but is not a directory: $source"
        }
        $sourceReparsePoints = @(Get-ReparsePointsInPath -Path $source)
        if ($sourceReparsePoints.Count -gt 0) {
            if ($ReparsePointMode -eq 'Skip') {
                foreach ($sourceReparse in $sourceReparsePoints) { $skippedReparsePoints.Add($sourceReparse) }
                if ($isDatabaseSource) { throw "Required WMP database source is behind one or more reparse points; use -ReparsePointMode CopyTarget: $($sourceReparsePoints -join ', ')" }

                # The source will not be copied, but still resolve its
                # effective location for the destination-overlap check.
                # Otherwise -Force could delete a destination located
                # inside the skipped link's target tree.
                try { $sourceFull = [System.IO.Path]::GetFullPath((Resolve-FinalFileSystemPath -Path $source)).TrimEnd('\', '/') }
                catch { throw "Could not safely resolve skipped playlist source '$source' for overlap checking: $($_.Exception.Message)" }
                $skipSourceRoot = $true
            }
            else {
                $newEvents = [System.Collections.Generic.List[object]]::new()
                foreach ($sourceReparse in $sourceReparsePoints) {
                    $sourceLinkInfo = Get-ReparsePointInfo -Path $sourceReparse
                    if (-not $sourceLinkInfo.Supported -or $sourceLinkInfo.Kind -eq 'MountPoint') {
                        if ($isDatabaseSource) { throw "Required WMP database source contains unsupported reparse point ($($sourceLinkInfo.Kind), $($sourceLinkInfo.Tag)): $sourceReparse" }
                        $skippedReparsePoints.Add($sourceReparse)
                        continue
                    }
                    $event = [PSCustomObject]@{ LinkPath=$sourceReparse; TargetPath=$sourceLinkInfo.TargetPath; Type=$sourceLinkInfo.Kind; Tag=$sourceLinkInfo.Tag; SourceRoot=$null; Result='Pending' }
                    $followedReparsePoints.Add($event)
                    $newEvents.Add($event)
                }

                if ($newEvents.Count -ne $sourceReparsePoints.Count) {
                    if ($isDatabaseSource) { throw "Required WMP database source contains an unsupported reparse point: $source" }
                    foreach ($sourceReparse in $sourceReparsePoints) { $skippedReparsePoints.Add($sourceReparse) }
                    foreach ($event in $newEvents) { $event.Result = 'NotFollowedUnsupportedComponent' }

                    # Even an omitted playlist root must be resolved for
                    # overlap safety before a destination can be created or
                    # an existing destination can be deleted.
                    try { $sourceFull = [System.IO.Path]::GetFullPath((Resolve-FinalFileSystemPath -Path $source)).TrimEnd('\', '/') }
                    catch { throw "Could not safely resolve unsupported playlist source '$source' for overlap checking: $($_.Exception.Message)" }
                    $skipSourceRoot = $true
                }
                else {
                    try { $sourceFull = [System.IO.Path]::GetFullPath((Resolve-FinalFileSystemPath -Path $source)).TrimEnd('\', '/') }
                    catch { throw "Could not resolve source path '$source': $($_.Exception.Message)" }
                    foreach ($event in $newEvents) { $event.SourceRoot = $sourceFull }
                    if ($isDatabaseSource) {
                        $databaseSource = $sourceFull
                        $databaseTarget = Join-Path $Destination 'Database\Microsoft Media Player'
                    }
                }
            }
        }
    }

    $candidatePaths = @($sourceFull, [System.IO.Path]::GetFullPath($source).TrimEnd('\', '/')) | Select-Object -Unique
    foreach ($candidate in $candidatePaths) {
        if ($destFull.Equals($candidate,[StringComparison]::OrdinalIgnoreCase) -or
            $destFull.StartsWith($candidate + [System.IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase) -or
            $candidate.StartsWith($destFull + [System.IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase)) {
            throw "Destination overlaps source directory '$source' (resolved path: '$candidate')."
        }
    }
    if (-not $isDatabaseSource -and $null -ne $sourceAttributes -and -not $skipSourceRoot) { $resolvedPlaylistSources.Add($sourceFull) }
}
$playlistSources = @($resolvedPlaylistSources.ToArray() | Select-Object -Unique)

# ----------------------------------------------------------------------
# Identify WMP blockers.
# ----------------------------------------------------------------------

# Wrapped in @() because an empty List[object] collapses to $null when
# returned from a function, and StrictMode Latest throws on $null.Count.
$blockingProcesses = @(Get-WmpBlockers)

$blockingNames = if ($blockingProcesses.Count -gt 0) {
    ($blockingProcesses | ForEach-Object { $_.Name } | Sort-Object -Unique) -join ', '
} else {
    ''
}

if ($blockingProcesses.Count -gt 0 -and -not $ForceCloseWmp) {
    throw ("Windows Media Player resources are in use ($blockingNames). " +
        'Close Windows Media Player and the WMP Network Sharing Service, ' +
        'or rerun with -ForceCloseWmp to stop them automatically.')
}

# ----------------------------------------------------------------------
# Build the list of top-level directories to exclude from the WMP
# database copy. Both caches are optional and independent.
# ----------------------------------------------------------------------

$databaseExclude = @()
if ($SkipArtCache) {
    $databaseExclude += 'Art Cache'
}
if ($SkipTranscodedFilesCache) {
    $databaseExclude += 'Transcoded Files Cache'
}

# ----------------------------------------------------------------------
# Estimate source size and check free space before copying.
# ----------------------------------------------------------------------

Write-Host 'Estimating source size...' -ForegroundColor Cyan

[long]$sourceBytes = 0
try {
    $sourceBytes += Get-TreeSize -Path $databaseSource -ExcludeTopLevel $databaseExclude -ReparsePointMode $ReparsePointMode -DestinationRoot $Destination
    foreach ($src in $playlistSources) {
        $sourceBytes += Get-TreeSize -Path $src -ReparsePointMode $ReparsePointMode -DestinationRoot $Destination
    }
}
catch {
    throw ("Could not estimate source size: $($_.Exception.Message). " +
        'A directory in the source tree cannot be read; fix its permissions ' +
        'or exclude it with -SkipArtCache / -SkipTranscodedFilesCache if applicable.')
}

$estimatedMb = if ($sourceBytes -gt 0) {
    [math]::Round($sourceBytes / 1MB, 2)
} else {
    0
}

$destRootForSpace = [System.IO.Path]::GetPathRoot($Destination)
$freeBytes = $null

# UNC paths (\\server\share\...) cannot be queried with
# DriveInfo.AvailableFreeSpace. Warn explicitly so the user is not
# left assuming the check ran.
if ($destRootForSpace -and $destRootForSpace.StartsWith('\\')) {
    if ($sourceBytes -gt 0) {
        Write-Warning "Free-space check skipped for network destination: $Destination"
    }
}
elseif ($destRootForSpace) {
    try {
        $freeBytes = (New-Object System.IO.DriveInfo($destRootForSpace)).AvailableFreeSpace
    }
    catch {
        Write-Verbose "Could not determine free space for '$destRootForSpace': $($_.Exception.Message)"
    }
}

if ($null -ne $freeBytes -and $sourceBytes -gt 0) {
    $requiredBytes = [long]($sourceBytes * 1.1)
    if ($freeBytes -lt $requiredBytes) {
        $spaceMsg = ("Not enough free space at $destRootForSpace. " +
            "Required ~$requiredBytes bytes, available $freeBytes bytes.")

        if ($WhatIfPreference) {
            Write-Warning $spaceMsg
        }
        else {
            throw $spaceMsg
        }
    }
}

# ----------------------------------------------------------------------
# ShouldProcess gate. -WhatIf stops here; -Confirm prompts once for
# the combined action, including the deletion of an existing backup
# when -Force was used.
# ----------------------------------------------------------------------

Write-Host "Database source : $databaseSource"
Write-Host "Destination     : $Destination"
Write-Host "Estimated size  : $estimatedMb MB"
Write-Host "On failure      : $OnFailure"
Write-Host "Reparse points  : $ReparsePointMode"
if ($SkipArtCache) {
    Write-Host 'Art Cache       : skipped'
}
if ($SkipTranscodedFilesCache) {
    Write-Host 'Transcoded Cache: skipped'
}
if ($destinationAlreadyExists) {
    Write-Host 'Existing backup : will be deleted (-Force)' -ForegroundColor Yellow
}
if ($blockingProcesses.Count -gt 0) {
    Write-Host "Blocking procs  : $blockingNames (will be force-stopped)" -ForegroundColor Yellow
}

if ($destinationAlreadyExists -and $blockingProcesses.Count -gt 0) {
    $shouldProcessAction = "Force-stop $blockingNames, delete existing '$Destination', then create Windows Media Player library backup"
}
elseif ($destinationAlreadyExists) {
    $shouldProcessAction = "Delete existing '$Destination', then create Windows Media Player library backup"
}
elseif ($blockingProcesses.Count -gt 0) {
    $shouldProcessAction = "Force-stop $blockingNames, then create Windows Media Player library backup"
}
else {
    $shouldProcessAction = 'Create Windows Media Player library backup'
}

if (-not $PSCmdlet.ShouldProcess($Destination, $shouldProcessAction)) {
    Write-Host 'Backup was not started.' -ForegroundColor Yellow
    return
}

# ----------------------------------------------------------------------
# Acquire a per-destination lock file so two concurrent runs from the
# same user's temporary directory cannot race on the same backup
# directory. This is intentionally not a machine-wide or distributed
# network lock: different users or computers may have different TEMP
# directories.
#
# File.Open with FileMode.CreateNew is atomic at the OS level: exactly
# one of two competing callers succeeds, the other gets an IOException.
# FileShare.None keeps the file open and non-deletable by another
# process for the duration of the backup.
# ----------------------------------------------------------------------

$sha256 = [System.Security.Cryptography.SHA256]::Create()
try {
    $destHashBytes = $sha256.ComputeHash(
        [System.Text.Encoding]::UTF8.GetBytes($Destination.ToLowerInvariant())
    )
}
finally {
    $sha256.Dispose()
}
$destHash = [System.BitConverter]::ToString($destHashBytes).Replace('-', '').Substring(0, 16).ToLowerInvariant()
$lockFile = Join-Path ([System.IO.Path]::GetTempPath()) "wmp-backup-$destHash.lock"

$lockStream = $null
try {
    $lockStream = [System.IO.File]::Open(
        $lockFile,
        [System.IO.FileMode]::CreateNew,
        [System.IO.FileAccess]::Write,
        [System.IO.FileShare]::None
    )
}
catch {
    # Distinguish two failure modes:
    #
    #   1. The lock file exists after the failure. Either another backup
    #      is running (the holder has FileShare.None, so the metadata is
    #      not readable right now), or a stale lock from a crashed run
    #      remains (the file is unlocked and its metadata can be read).
    #      Report a lock-contention error and include the metadata if it
    #      is available.
    #
    #   2. The lock file does not exist. File.Open(CreateNew) failed for
    #      an environment reason (access denied to the temp directory,
    #      disk full, temp directory unavailable). That is not a
    #      contention error; report the original error directly.
    if (Test-Path -LiteralPath $lockFile) {
        $lockContent = $null
        try {
            $lockContent = [System.IO.File]::ReadAllText($lockFile, [System.Text.Encoding]::UTF8)
        }
        catch {
            # Still locked by the holder; metadata is not readable right now.
        }

        $baseMessage = "Another backup may be running. The lock file is: $lockFile. " +
            'If no other backup is running, delete it manually. ' +
            "Original error: $($_.Exception.Message)"

        if (-not [string]::IsNullOrWhiteSpace($lockContent)) {
            throw ("$baseMessage`nLock file contents:`n$lockContent")
        }
        else {
            throw $baseMessage
        }
    }
    else {
        throw ("Could not create lock file '$lockFile': $($_.Exception.Message). " +
            'This is not a lock-contention error: the lock file could not be created at all. ' +
            'Check access to the temp directory, free space on the temp drive, and that ' +
            'the temp directory exists.')
    }
}

# The lock is now held (the stream is open with FileShare.None). Write
# metadata for post-mortem inspection of a stale lock: while the lock
# is held, FileShare.None prevents anyone else from reading it; once
# the holder exits (normally or on crash), the file becomes readable
# and the metadata identifies the run. A failure to write the metadata
# is non-fatal — the lock is already held — so warn and continue.
try {
    $currentUserSidForLock = $null
    try {
        $currentUserSidForLock = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    }
    catch {
        $currentUserSidForLock = ''
    }

    $lockMetadata = @(
        "ProcessId    : $PID"
        "ComputerName : $env:COMPUTERNAME"
        "UserName     : $env:USERNAME"
        "UserSid      : $currentUserSidForLock"
        "CreatedUtc   : $([DateTime]::UtcNow.ToString('o'))"
        "Destination  : $Destination"
    ) -join [Environment]::NewLine

    $lockBytes = [System.Text.Encoding]::UTF8.GetBytes($lockMetadata)
    $lockStream.Write($lockBytes, 0, $lockBytes.Length)
    $lockStream.Flush()
}
catch {
    Write-Warning "Could not write metadata to lock file '$lockFile': $($_.Exception.Message). The lock is still held."
}

try {
    # ------------------------------------------------------------------
    # Force-stop blocking processes before touching the destination.
    # If this fails, no destination directory is created or deleted,
    # so a partial backup cannot be left behind and an existing backup
    # is preserved.
    #
    # wmplayer.exe is a per-user process: only instances owned by the
    # current user are stopped. Ownership is compared by user SID,
    # not by the DOMAIN\User string, so the check does not depend on
    # the account name format. A wmplayer.exe owned by another user
    # session, or one whose owner SID cannot be determined, is not
    # touched, and the run fails with a clear error. wmpnetwk.exe and
    # WMPNetworkSvc are shared across user sessions; stopping them
    # affects everyone on the machine.
    # ------------------------------------------------------------------

    if ($blockingProcesses.Count -gt 0) {
        Write-Host "Stopping blocking processes: $blockingNames" -ForegroundColor Yellow

        $currentUserSid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $stopErrors = [System.Collections.Generic.List[string]]::new()

        foreach ($blocker in $blockingProcesses) {
            if ($blocker.Kind -eq 'Service') {
                Write-Verbose "Stopping service: $($blocker.Name)"
                try {
                    Stop-Service -Name $blocker.Name -Force -ErrorAction Stop
                }
                catch {
                    $stopErrors.Add("Could not stop service '$($blocker.Name)': $($_.Exception.Message)")
                }
            }
            elseif ($blocker.Name -eq 'wmplayer') {
                # Per-user process: verify the owner before stopping.
                # Ownership is compared by SID, not by name, to avoid
                # depending on the DOMAIN\User string format.
                # Fail closed: if the SID cannot be determined, do NOT
                # stop the process. Stopping an unverified process could
                # terminate another user's WMP session.
                $ownerSid = $null
                try {
                    $cimProc = Get-CimInstance -ClassName Win32_Process `
                        -Filter "ProcessId=$($blocker.ProcessId)" `
                        -ErrorAction SilentlyContinue
                    if ($cimProc) {
                        $ownerSidInfo = Invoke-CimMethod -InputObject $cimProc `
                            -MethodName GetOwnerSid -ErrorAction SilentlyContinue
                        if ($ownerSidInfo -and $ownerSidInfo.ReturnValue -eq 0) {
                            $ownerSid = [string]$ownerSidInfo.Sid
                        }
                        else {
                            Write-Verbose ("GetOwnerSid returned no usable SID for wmplayer PID " +
                                "$($blocker.ProcessId): ReturnValue=$($ownerSidInfo.ReturnValue)")
                        }
                    }
                    else {
                        Write-Verbose "Could not query Win32_Process for wmplayer PID $($blocker.ProcessId)"
                    }
                }
                catch {
                    Write-Verbose "Could not determine owner SID for wmplayer PID $($blocker.ProcessId): $($_.Exception.Message)"
                }

                if ([string]::IsNullOrWhiteSpace($ownerSid)) {
                    $stopErrors.Add(
                        "Could not determine owner SID of wmplayer PID $($blocker.ProcessId). Process was not stopped."
                    )
                }
                elseif ($ownerSid -ne $currentUserSid) {
                    # Best-effort account name for the message. If the
                    # SID cannot be translated, show the SID alone.
                    $ownerLabel = $ownerSid
                    try {
                        $ownerLabel = (New-Object System.Security.Principal.SecurityIdentifier($ownerSid)).Translate([System.Security.Principal.NTAccount]).Value
                    }
                    catch {
                        # Keep the SID as the label.
                    }

                    $stopErrors.Add(
                        "Process 'wmplayer' (PID $($blocker.ProcessId)) is owned by '$ownerLabel' (SID $ownerSid). Process was not stopped."
                    )
                }
                else {
                    Write-Verbose "Stopping wmplayer PID $($blocker.ProcessId) (owner SID: $ownerSid)"
                    try {
                        Stop-Process -Id $blocker.ProcessId -Force -ErrorAction Stop
                    }
                    catch {
                        # If the process already exited between detection
                        # and stop, that is fine. Otherwise record the
                        # actual error.
                        if (Get-Process -Id $blocker.ProcessId -ErrorAction SilentlyContinue) {
                            $stopErrors.Add("Could not stop 'wmplayer' (PID $($blocker.ProcessId)): $($_.Exception.Message)")
                        }
                        else {
                            Write-Verbose "wmplayer PID $($blocker.ProcessId) already exited"
                        }
                    }
                }
            }
            else {
                # wmpnetwk is a shared service worker, not per-user.
                Write-Verbose "Stopping $($blocker.Name) PID $($blocker.ProcessId)"
                try {
                    Stop-Process -Id $blocker.ProcessId -Force -ErrorAction Stop
                }
                catch {
                    if (Get-Process -Id $blocker.ProcessId -ErrorAction SilentlyContinue) {
                        $stopErrors.Add("Could not stop '$($blocker.Name)' (PID $($blocker.ProcessId)): $($_.Exception.Message)")
                    }
                    else {
                        Write-Verbose "$($blocker.Name) PID $($blocker.ProcessId) already exited"
                    }
                }
            }
        }

        if ($stopErrors.Count -gt 0) {
            throw ("Could not stop all blocking WMP resources:`n - " + ($stopErrors -join "`n - "))
        }

        # Wait for processes to exit and file handles to be released.
        $deadline = [DateTime]::UtcNow.AddSeconds(15)
        $stillBlocking = $true
        while ($stillBlocking -and [DateTime]::UtcNow -lt $deadline) {
            $stillBlocking = $false
            foreach ($blocker in $blockingProcesses) {
                if ($blocker.Kind -eq 'Process') {
                    if (Get-Process -Id $blocker.ProcessId -ErrorAction SilentlyContinue) {
                        $stillBlocking = $true
                        break
                    }
                }
                else {
                    $svc = Get-Service -Name $blocker.Name -ErrorAction SilentlyContinue
                    if ($svc -and $svc.Status -ne 'Stopped') {
                        $stillBlocking = $true
                        break
                    }
                }
            }
            if ($stillBlocking) {
                Start-Sleep -Milliseconds 500
            }
        }

        if ($stillBlocking) {
            throw ("Blocking processes or services did not stop within 15 seconds ($blockingNames). " +
                'If WMPNetworkSvc is the blocker, rerun this script from an elevated PowerShell session.')
        }

        Write-Host "Blocking processes stopped: $blockingNames" -ForegroundColor Yellow
    }

    # Recheck immediately before any destructive destination operation.
    # If WMP was started again after initial detection, stop it when
    # -ForceCloseWmp was requested; otherwise abort and preserve any
    # existing backup.
    $lateBlockers = @(Get-WmpBlockers)
    if ($lateBlockers.Count -gt 0) {
        if (-not $ForceCloseWmp) {
            $lateNames = @($lateBlockers | ForEach-Object {
                if ($_.Kind -eq 'Process') { "$($_.Name) (PID $($_.ProcessId))" } else { $_.Name }
            }) -join ', '
            throw "WMP became active again before backup started: $lateNames. Close WMP and rerun with -ForceCloseWmp if appropriate."
        }
        Stop-WmpBlockersSafely -Blockers $lateBlockers
        $blockingProcesses = @($blockingProcesses) + @($lateBlockers)
        $blockingNames = @($blockingProcesses | ForEach-Object { $_.Name } | Sort-Object -Unique) -join ', '
    }

    # ------------------------------------------------------------------
    # -Force: remove the existing destination now, after confirmation
    # and after blockers are stopped. Failure to remove aborts the run
    # before anything is written. A reparse point in the destination
    # path (including the leaf) was already rejected earlier, so only
    # a real directory reaches here.
    #
    # Additionally, refuse to delete an existing destination whose tree
    # contains any reparse point (symlink or junction). Remove-Item
    # -Recurse -Force behaviour with nested reparse points is not
    # reliably safe in Windows PowerShell 5.1: some builds follow
    # junctions and delete target contents. Rather than rely on that,
    # enumerate the tree first and abort if any link is found.
    # ------------------------------------------------------------------

    if ($destinationAlreadyExists) {
        $destinationReparsePoints = @(Get-ReparsePointsInTree -Path $Destination)

        if ($destinationReparsePoints.Count -gt 0) {
            $shown = @($destinationReparsePoints | Select-Object -First 10)
            $list = $shown -join [Environment]::NewLine

            $suffix = ''
            if ($destinationReparsePoints.Count -gt $shown.Count) {
                $remaining = $destinationReparsePoints.Count - $shown.Count
                $suffix = [Environment]::NewLine + "... and $remaining more"
            }

            throw ("Refusing to delete existing destination because it contains " +
                "$($destinationReparsePoints.Count) reparse point(s). " +
                'Remove-Item -Recurse -Force behaviour with nested junctions/symlinks ' +
                'is not reliably safe in Windows PowerShell 5.1. ' +
                "Remove the links manually or choose a different destination.`n" +
                "$list$suffix")
        }

        try {
            Remove-BackupDirectorySafely -Path $Destination
            Write-Host "Removed existing destination: $Destination" -ForegroundColor Yellow
        }
        catch {
            throw "Could not remove existing destination '$Destination': $($_.Exception.Message)"
        }
    }

    [void][System.IO.Directory]::CreateDirectory($Destination)

    $player = $null
    $mediaCollection = $null
    $audioPlaylist = $null
    $playlistCollection = $null
    $playlistArray = $null
    $wmpVersion = $null

    $tracks = [System.Collections.Generic.List[object]]::new()
    $playlists = [System.Collections.Generic.List[object]]::new()
    $backupErrors = [System.Collections.Generic.List[string]]::new()

    $fatalError = $null
    $backupStatus = 'InProgress'
    $manifestFiles = [System.Collections.Generic.List[object]]::new()

    # Initialise source counts so library.json can record them even
    # when the WMP COM phase fails before the count is read.
    $trackCount = 0
    $playlistCount = 0

    $scriptHash = $null
    if (-not [string]::IsNullOrWhiteSpace($PSCommandPath) -and
        (Test-Path -LiteralPath $PSCommandPath -PathType Leaf)) {
        try {
            $scriptHash = (Get-FileHash -LiteralPath $PSCommandPath -Algorithm SHA256).Hash.ToLowerInvariant()
        }
        catch {
            Write-Verbose "Could not hash script file: $($_.Exception.Message)"
        }
    }

    try {
        # --------------------------------------------------------------
        # Copy the native WMP database and related files.
        #
        # Disk-full errors during the copy are translated into a
        # clearer fatal message; the original exception is preserved
        # as InnerException so diagnostics keep the full chain.
        # --------------------------------------------------------------

        try {
            $copyTimeBlockers = @(Get-WmpBlockers)
            if ($copyTimeBlockers.Count -gt 0) {
                if (-not $ForceCloseWmp) {
                    $copyTimeNames = @($copyTimeBlockers | ForEach-Object {
                        if ($_.Kind -eq 'Process') { "$($_.Name) (PID $($_.ProcessId))" } else { $_.Name }
                    }) -join ', '
                    throw "WMP is active immediately before database copy: $copyTimeNames. Close WMP and rerun with -ForceCloseWmp if appropriate."
                }
                Stop-WmpBlockersSafely -Blockers $copyTimeBlockers
                $blockingProcesses = @($blockingProcesses) + @($copyTimeBlockers)
                $blockingNames = @($blockingProcesses | ForEach-Object { $_.Name } | Sort-Object -Unique) -join ', '
            }

            if (-not (Copy-BackupDirectory -Source $databaseSource -Target $databaseTarget `
                        -ExcludeTopLevel $databaseExclude -SkippedReparsePoints $skippedReparsePoints `
                        -FollowedReparsePoints $followedReparsePoints -ReparsePointMode $ReparsePointMode -DestinationRoot $Destination)) {
                throw "WMP database directory not found: $databaseSource"
            }
        }
        catch {
            Set-FollowedReparsePointResult -Items $followedReparsePoints -SourceRoot $databaseSource -Result 'FailedOrPartial'
            if (Test-DiskFullError -ErrorRecord $_) {
                $ex = New-Object System.IO.IOException(
                    'Not enough space on the destination drive while copying the WMP database. Free space and retry.',
                    $_.Exception)
                throw $ex
            }
            throw
        }

        # --------------------------------------------------------------
        # Copy common WMP playlist folders (if present).
        #
        # Non-disk-full errors are non-fatal for a single playlist
        # folder: they are recorded and the run continues. A disk-full
        # condition is fatal: the whole destination is out of space and
        # nothing meaningful can be written after it.
        # --------------------------------------------------------------

        $playlistIndex = 0
        foreach ($source in $playlistSources) {
            # Preflight confirmed that this source existed. Do not use
            # Test-Path here: an access error or a source disappearing
            # after preflight must not be silently mistaken for an
            # optional, absent playlist folder.
            $playlistSourceItem = Get-Item -LiteralPath $source -Force -ErrorAction Stop
            if (-not $playlistSourceItem.PSIsContainer) {
                throw "Playlist source is no longer a directory: $source"
            }

            $playlistIndex++
            $target = Join-Path $Destination ('Playlists\Source-{0}' -f $playlistIndex)

            try {
                [void](Copy-BackupDirectory -Source $source -Target $target `
                        -SkippedReparsePoints $skippedReparsePoints -FollowedReparsePoints $followedReparsePoints `
                        -ReparsePointMode $ReparsePointMode -DestinationRoot $Destination)
            }
            catch {
                Set-FollowedReparsePointResult -Items $followedReparsePoints -SourceRoot $source -Result 'FailedOrPartial'
                if (Test-DiskFullError -ErrorRecord $_) {
                    $ex = New-Object System.IO.IOException(
                        "Not enough space on the destination drive while copying '$source'. Free space and retry.",
                        $_.Exception)
                    throw $ex
                }
                $message = "Playlist folder copy failed ('$source'): $((Format-ErrorDetail -ErrorRecord $_))"
                $backupErrors.Add($message)
                Write-Warning $message
            }
        }

        # --------------------------------------------------------------
        # Connect to WMP and export audio records.
        # --------------------------------------------------------------

        # Do not rely on temporary COM property results: keep explicit
        # references so every RCW can be released deterministically.
        $player = New-Object -ComObject WMPlayer.OCX
        $mediaCollection = $player.mediaCollection
        $playlistCollection = $player.playlistCollection

        try {
            $wmpVersion = [string]$player.versionInfo
        }
        catch {
            Write-Verbose "Could not read WMP versionInfo: $($_.Exception.Message)"
        }

        $audioPlaylist = $mediaCollection.getByAttribute('MediaType', 'audio')
        $trackCount = [int]$audioPlaylist.count

        Write-Host "Audio records: $trackCount" -ForegroundColor Cyan

        $lastPercent = -1

        for ($i = 0; $i -lt $trackCount; $i++) {
            $media = $null

            try {
                $media = $audioPlaylist.Item($i)

                $track = [ordered]@{
                    Name            = [string]$media.name
                    SourceURL       = [string]$media.sourceURL
                    DurationSeconds = [double]$media.duration
                    Duration        = [string]$media.durationString
                    Attributes      = (Get-WmpAttributes -Item $media -Warnings $backupErrors)
                }

                $tracks.Add([PSCustomObject]$track)
            }
            catch {
                $message = "Track $i failed: $((Format-ErrorDetail -ErrorRecord $_))"
                $backupErrors.Add($message)
                Write-Warning $message
            }
            finally {
                Release-ComObject $media
            }

            $percentComplete = if ($trackCount -gt 0) {
                [int](($i + 1) / $trackCount * 100)
            }
            else {
                100
            }

            if ($percentComplete -ne $lastPercent) {
                $lastPercent = $percentComplete
                Write-Progress `
                    -Activity 'Exporting music library' `
                    -Status "$($i + 1) / $trackCount" `
                    -PercentComplete $percentComplete
            }
        }

        Write-Progress -Activity 'Exporting music library' -Completed

        # --------------------------------------------------------------
        # Export playlists, playlist attributes, and playlist members.
        # --------------------------------------------------------------

        $playlistArray = $playlistCollection.getAll()
        $playlistCount = [int]$playlistArray.Count

        Write-Host "Playlists: $playlistCount" -ForegroundColor Cyan

        for ($i = 0; $i -lt $playlistCount; $i++) {
            $playlist = $null

            try {
                $playlist = $playlistArray.Item($i)
                $members = [System.Collections.Generic.List[object]]::new()
                $memberCount = [int]$playlist.count

                for ($j = 0; $j -lt $memberCount; $j++) {
                    $media = $null

                    try {
                        $media = $playlist.Item($j)
                        $members.Add([PSCustomObject]@{
                            Name      = [string]$media.name
                            SourceURL = [string]$media.sourceURL
                        })
                    }
                    catch {
                        $message = "Playlist item $i/$j failed: $((Format-ErrorDetail -ErrorRecord $_))"
                        $backupErrors.Add($message)
                        Write-Warning $message
                    }
                    finally {
                        Release-ComObject $media
                    }
                }

                $playlists.Add([PSCustomObject]@{
                    Index               = $i
                    Name                = [string]$playlist.name
                    # Count is the source count; ExportedMemberCount is
                    # what actually made it into Members. The two differ
                    # when individual members fail to read.
                    Count               = $memberCount
                    ExportedMemberCount = $members.Count
                    Attributes          = (Get-WmpAttributes -Item $playlist -Warnings $backupErrors)
                    Members             = @($members.ToArray())
                })
            }
            catch {
                $message = "Playlist $i failed: $((Format-ErrorDetail -ErrorRecord $_))"
                $backupErrors.Add($message)
                Write-Warning $message
            }
            finally {
                Release-ComObject $playlist
            }
        }

        # If WMP was started while the database was being copied or
        # metadata was being exported, the database snapshot may no
        # longer be trustworthy. Stop newly started blockers when
        # requested, but still mark this run Failed conservatively.
        $endBlockers = @(Get-WmpBlockers)
        if ($endBlockers.Count -gt 0) {
            if ($ForceCloseWmp) {
                Stop-WmpBlockersSafely -Blockers $endBlockers
                $blockingProcesses = @($blockingProcesses) + @($endBlockers)
                $blockingNames = @($blockingProcesses | ForEach-Object { $_.Name } | Sort-Object -Unique) -join ', '
            }
            $endNames = @($endBlockers | ForEach-Object {
                if ($_.Kind -eq 'Process') { "$($_.Name) (PID $($_.ProcessId))" } else { $_.Name }
            }) -join ', '
            throw "WMP became active during the backup ($endNames). The database snapshot may be inconsistent; this backup is marked Failed."
        }
    }
    catch {
        $fatalError = Format-ErrorDetail -ErrorRecord $_
        $backupErrors.Add("Fatal error: $fatalError")
        $backupStatus = 'Failed'
    }
    finally {
        # Release the COM objects acquired above. Each is released
        # exactly once, in reverse acquisition order.
        Release-ComObject $playlistArray
        Release-ComObject $playlistCollection
        Release-ComObject $audioPlaylist
        Release-ComObject $mediaCollection
        Release-ComObject $player
    }

    # A skipped source reparse point means the copied tree is not a
    # byte-for-byte representation of the source tree. Keep the safe
    # skip behaviour, but make the omission visible in the final status.
    # Deduplicate followed-link diagnostics by link path and reparse tag.
    $reportedFollowed = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $uniqueFollowed = [System.Collections.Generic.List[object]]::new()
    foreach ($followed in $followedReparsePoints) {
        $key = $followed.LinkPath + '|' + $followed.Tag + '|' + [string]$followed.SourceRoot
        if ($reportedFollowed.Add($key)) { $uniqueFollowed.Add($followed) }
    }
    $followedReparsePoints = $uniqueFollowed

    $reportedSkipped = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($skippedPath in $skippedReparsePoints) {
        if ($reportedSkipped.Add($skippedPath)) {
            $backupErrors.Add("Skipped source item or reparse point: $skippedPath")
        }
    }

    # ------------------------------------------------------------------
    # Write library.json.
    #
    # TrackCount / PlaylistCount are the exported counts (what is in
    # Tracks / Playlists in this file). SourceTrackCount /
    # SourcePlaylistCount are the source counts reported by WMP. They
    # differ when individual items fail to read, which is how a later
    # restore can tell whether the export was complete.
    # ------------------------------------------------------------------

    try {
        $library = [ordered]@{
            SchemaVersion           = 1
            CreatedUtc              = [DateTime]::UtcNow.ToString('o')
            ComputerName            = $env:COMPUTERNAME
            UserName                = $env:USERNAME
            WmpVersion              = $wmpVersion
            ScriptSha256            = $scriptHash
            ReparsePointMode        = $ReparsePointMode
            TrackCount              = $tracks.Count
            SourceTrackCount        = $trackCount
            PlaylistCount           = $playlists.Count
            SourcePlaylistCount     = $playlistCount
            Tracks                  = @($tracks.ToArray())
            Playlists               = @($playlists.ToArray())
            SkippedReparsePoints    = @($skippedReparsePoints.ToArray())
            FollowedReparsePoints   = @($followedReparsePoints.ToArray())
            SkippedCacheDirectories = @($databaseExclude)
            ForceClosedProcesses    = @($blockingProcesses | ForEach-Object { $_.Name } | Sort-Object -Unique)
            BackupErrors            = @($backupErrors.ToArray())
        }

        Write-JsonFile `
            -Path (Join-Path $Destination 'library.json') `
            -InputObject $library `
            -Depth 100
    }
    catch {
        $message = "Could not write library.json: $((Format-ErrorDetail -ErrorRecord $_))"
        $backupErrors.Add($message)
        $backupStatus = 'Failed'
        Write-Warning $message
    }

    # Determine the intermediate status (may change again if the
    # manifest fails below).
    if ($null -eq $fatalError -and $backupStatus -ne 'Failed') {
        if ($backupErrors.Count -gt 0) {
            $backupStatus = 'CompletedWithWarnings'
        }
        else {
            $backupStatus = 'Completed'
        }
    }

    # ------------------------------------------------------------------
    # First failure pass: honor -OnFailure before manifest.
    #
    # In Delete mode the destination is removed here so the manifest
    # and status files are never created. In Marker mode INCOMPLETE.txt
    # is written here so it is included in the manifest hash list.
    # ------------------------------------------------------------------

    $destinationRemoved = $false

    if ($backupStatus -eq 'Failed' -and $OnFailure -eq 'Delete') {
        try {
            Remove-BackupDirectorySafely -Path $Destination
            $destinationRemoved = $true
            Write-Host "Removed failed backup directory: $Destination" -ForegroundColor Yellow
        }
        catch {
            Write-Warning "Could not remove failed backup directory: $($_.Exception.Message)"
        }
    }

    if (-not $destinationRemoved -and $backupStatus -eq 'Failed' -and $OnFailure -eq 'Marker') {
        Write-IncompleteMarker -Destination $Destination -Status $backupStatus `
            -FatalError $fatalError -Errors $backupErrors
    }

    # ------------------------------------------------------------------
    # Generate SHA-256 manifest. The manifest lists every file in the
    # destination except manifest.json and status.json:
    #   - manifest.json cannot hash itself;
    #   - status.json is written last, after the manifest, and reports
    #     the final status including whether the manifest was written.
    #
    # The enumeration is strict: -ErrorAction Stop is explicit, and
    # ErrorActionPreference = Stop already applies. An unreadable
    # directory would abort the enumeration and fail the manifest,
    # rather than producing an incomplete manifest silently.
    #
    # Each file is re-checked after hashing: Length and
    # LastWriteTimeUtc are re-read and compared. If either changed
    # between the initial enumeration and hashing, the hash does not
    # match the current content, so the manifest is treated as failed.
    # ------------------------------------------------------------------

    $manifestWritten = $false

    if (-not $destinationRemoved) {
        try {
            $manifestDestinationItem = Get-Item -LiteralPath $Destination -Force -ErrorAction Stop
            if (-not $manifestDestinationItem.PSIsContainer) {
                throw "Backup destination is no longer a directory: $Destination"
            }
            $treeInventory = Get-TreeFilesWithoutFollowingReparsePoints -Path $Destination
            if ($treeInventory.ReparsePoints.Count -gt 0) {
                throw ("Unexpected reparse point appeared inside the backup tree: " +
                    ($treeInventory.ReparsePoints -join '; '))
            }

            $manifestRootPath = Join-Path $Destination 'manifest.json'
            $statusRootPath = Join-Path $Destination 'status.json'
            $files = @($treeInventory.Files | Where-Object {
                -not $_.FullName.Equals($manifestRootPath, [StringComparison]::OrdinalIgnoreCase) -and
                -not $_.FullName.Equals($statusRootPath, [StringComparison]::OrdinalIgnoreCase)
            })

            foreach ($file in $files) {
                $relativePath = $file.FullName.Substring($Destination.Length).TrimStart([char[]]@('\', '/'))
                $linkInPath = Get-ReparsePointInPath -Path $file.FullName
                if ($linkInPath) {
                    throw "Reparse point appeared before manifest hashing: $linkInPath"
                }
                $hash = Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256

                $fileAfter = Get-Item -LiteralPath $file.FullName -Force -ErrorAction Stop
                if ($fileAfter.Length -ne $file.Length -or
                    $fileAfter.LastWriteTimeUtc -ne $file.LastWriteTimeUtc) {
                    throw ("File changed during manifest hashing: $($file.FullName) " +
                        "(length $($file.Length) -> $($fileAfter.Length))")
                }

                $manifestFiles.Add([PSCustomObject]@{
                    Path   = $relativePath
                    Length = $file.Length
                    SHA256 = $hash.Hash.ToLowerInvariant()
                })
            }

            $manifest = [ordered]@{
                SchemaVersion = 1
                CreatedUtc    = [DateTime]::UtcNow.ToString('o')
                Status        = $backupStatus
                ReparsePointMode = $ReparsePointMode
                FollowedReparsePoints = @($followedReparsePoints.ToArray())
                SkippedReparsePoints = @($skippedReparsePoints.ToArray())
                FileCount     = $manifestFiles.Count
                Files         = @($manifestFiles.ToArray())
                Errors        = @($backupErrors.ToArray())
                Note          = 'manifest.json and status.json are not included in the file hash list.'
            }

            Write-JsonFile `
                -Path (Join-Path $Destination 'manifest.json') `
                -InputObject $manifest `
                -Depth 20

            $manifestWritten = $true
        }
        catch {
            $manifestError = "Could not create manifest.json: $((Format-ErrorDetail -ErrorRecord $_))"
            $backupErrors.Add($manifestError)
            $backupStatus = 'Failed'
            Write-Warning $manifestError
        }
    }

    # ------------------------------------------------------------------
    # Second failure pass: the manifest step may have flipped the
    # status to Failed. Honour -OnFailure again for the things that
    # changed since the first pass.
    # ------------------------------------------------------------------

    if ($backupStatus -eq 'Failed' -and -not $destinationRemoved) {
        if ($OnFailure -eq 'Delete') {
            try {
                Remove-BackupDirectorySafely -Path $Destination
                $destinationRemoved = $true
                Write-Host "Removed failed backup directory: $Destination" -ForegroundColor Yellow
            }
            catch {
                Write-Warning "Could not remove failed backup directory: $($_.Exception.Message)"
            }
        }
        elseif ($OnFailure -eq 'Marker') {
            $incompletePath = Join-Path $Destination 'INCOMPLETE.txt'
            if (-not (Test-Path -LiteralPath $incompletePath)) {
                Write-IncompleteMarker -Destination $Destination -Status $backupStatus `
                    -FatalError $fatalError -Errors $backupErrors
            }
        }
    }

    # ------------------------------------------------------------------
    # Write status.json LAST. It reports the final status, all
    # accumulated errors, and whether manifest.json was written
    # successfully. status.json is not hashed in the manifest (the
    # manifest was written before status.json existed).
    #
    # If writing status.json fails, the backup itself may have been
    # complete — but the user has no final status record. Fallbacks:
    #   1. INCOMPLETE.txt is written in any -OnFailure mode. It is the
    #      last visible signal that the backup's status is unknown.
    #   2. For -OnFailure Delete, the destination is also removed;
    #      if removal fails, a warning is printed and the
    #      INCOMPLETE.txt from (1) remains as the fallback marker.
    #
    # Note: this fallback INCOMPLETE.txt is written AFTER manifest.json
    # has already been generated, so it is NOT included in the
    # manifest's file hash list. This is intentional — rewriting the
    # manifest after status.json would create a circular dependency
    # between the two files. The marker is still a visible signal on
    # disk that the backup is incomplete; the integrity of the main
    # data (library.json, database copy, playlist folders) is not
    # affected because those files were hashed before manifest.json
    # was written.
    # ------------------------------------------------------------------

    if (-not $destinationRemoved) {
        try {
            $statusDestinationItem = Get-Item -LiteralPath $Destination -Force -ErrorAction Stop
            if (-not $statusDestinationItem.PSIsContainer) {
                throw "Backup destination is no longer a directory: $Destination"
            }
            $status = [ordered]@{
                SchemaVersion   = 1
                CreatedUtc      = [DateTime]::UtcNow.ToString('o')
                Status          = $backupStatus
                ReparsePointMode = $ReparsePointMode
                FollowedReparsePoints = @($followedReparsePoints.ToArray())
                SkippedReparsePoints = @($skippedReparsePoints.ToArray())
                FatalError      = $fatalError
                Errors          = @($backupErrors.ToArray())
                ManifestWritten = $manifestWritten
            }

            Write-JsonFile `
                -Path (Join-Path $Destination 'status.json') `
                -InputObject $status
        }
        catch {
            $message = "Could not write status.json: $((Format-ErrorDetail -ErrorRecord $_))"
            $backupErrors.Add($message)
            $backupStatus = 'Failed'
            Write-Warning $message

            if (-not $destinationRemoved -and (Test-Path -LiteralPath $Destination -PathType Container)) {
                # Fallback 1: INCOMPLETE.txt in any -OnFailure mode.
                Write-IncompleteMarker -Destination $Destination -Status $backupStatus `
                    -FatalError $fatalError -Errors $backupErrors

                # Fallback 2: for Delete mode, also attempt removal.
                if ($OnFailure -eq 'Delete') {
                    try {
                        Remove-BackupDirectorySafely -Path $Destination
                        $destinationRemoved = $true
                        Write-Host "Removed failed backup directory: $Destination" -ForegroundColor Yellow
                    }
                    catch {
                        Write-Warning ("Could not remove failed backup directory after status.json write failure: " +
                            "$($_.Exception.Message). INCOMPLETE.txt was written as fallback.")
                    }
                }
            }
        }
    }

    # ------------------------------------------------------------------
    # Summary and exit status.
    # ------------------------------------------------------------------

    Write-Host ''
    Write-Host "Backup status: $backupStatus" -ForegroundColor $(
        if ($backupStatus -eq 'Completed') { 'Green' }
        elseif ($backupStatus -eq 'CompletedWithWarnings') { 'Yellow' }
        else { 'Red' }
    )
    if (-not $destinationRemoved) {
        Write-Host "Destination: $Destination"
    }
    else {
        Write-Host "Destination: $Destination (removed on failure)"
    }
    if ($blockingProcesses.Count -gt 0) {
        Write-Host "Force-stopped: $blockingNames"
    }
    if ($databaseExclude.Count -gt 0) {
        Write-Host "Skipped caches: $($databaseExclude -join ', ')"
    }
    Write-Host "Tracks exported: $($tracks.Count) (source: $trackCount)"
    Write-Host "Playlists exported: $($playlists.Count) (source: $playlistCount)"
    Write-Host "Files hashed: $($manifestFiles.Count)"
    Write-Host "Manifest written: $manifestWritten"
    Write-Host "Skipped reparse points: $($skippedReparsePoints.Count)"
    Write-Host "Followed reparse points: $($followedReparsePoints.Count)"
    Write-Host "Errors: $($backupErrors.Count)"

    if ($backupStatus -eq 'Failed') {
        # Do not call exit from a dot-sourced script: it would close the
        # caller's session. Dot-sourcing callers get a catchable exception.
        # Under -OnFailure Delete the destination (and with it status.json
        # and any INCOMPLETE.txt) may already be gone; do not point the
        # caller at files that no longer exist.
        $isDotSourced = $MyInvocation.InvocationName -eq '.'

        if ($isDotSourced) {
            if ($destinationRemoved) {
                throw 'Backup failed. The destination directory was removed according to -OnFailure Delete.'
            }
            else {
                throw "Backup failed. See '$Destination\status.json' for details."
            }
        }
        else {
            exit 1
        }
    }
}
finally {
    # Release the lock stream first so the lock file is unlocked and
    # can be removed below. On Windows a file open with FileShare.None
    # cannot be deleted by another handle, including our own subsequent
    # Remove-Item.
    try {
        if ($null -ne $lockStream) {
            $lockStream.Dispose()
            $lockStream = $null
        }
    }
    catch {
        Write-Verbose "Could not dispose lock stream: $($_.Exception.Message)"
    }

    try {
        if (Test-Path -LiteralPath $lockFile) {
            Remove-Item -LiteralPath $lockFile -Force -ErrorAction SilentlyContinue
        }
    }
    catch {
        Write-Verbose "Could not remove lock file: $($_.Exception.Message)"
    }
}