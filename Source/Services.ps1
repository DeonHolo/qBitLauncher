# Side-effect-free definitions for settings, user state, logging and job coordination.
function Get-AppDataDirectory {
    $override = Get-Variable -Name DataDirectory -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    if (-not [string]::IsNullOrWhiteSpace($override)) {
        return [IO.Path]::GetFullPath($override)
    }
    if (-not [string]::IsNullOrWhiteSpace($env:QBITLAUNCHER_DATA_DIRECTORY)) {
        return [IO.Path]::GetFullPath($env:QBITLAUNCHER_DATA_DIRECTORY)
    }
    $base = [Environment]::GetFolderPath('LocalApplicationData')
    if ([string]::IsNullOrWhiteSpace($base)) { throw 'The current user has no local application data directory.' }
    return Join-Path $base 'qBitLauncher'
}

function Initialize-SettingsUtil {
    if ('QBitLauncher.SettingsUtil' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Management.Automation;
namespace QBitLauncher {
    public static class SettingsUtil {
        static object Unwrap(object value) {
            PSObject pso = value as PSObject;
            if (pso != null && !(pso.BaseObject is PSCustomObject)) return pso.BaseObject;
            return value;
        }
        public static object ToHashtable(object value) {
            value = Unwrap(value);
            if (value == null || value is string || value is ValueType) return value;
            IDictionary dict = value as IDictionary;
            if (dict != null) {
                Hashtable result = new Hashtable(StringComparer.OrdinalIgnoreCase);
                foreach (DictionaryEntry entry in dict) result[Convert.ToString(entry.Key)] = ToHashtable(entry.Value);
                return result;
            }
            PSObject pso = value as PSObject;
            if (pso != null) {
                Hashtable result = new Hashtable(StringComparer.OrdinalIgnoreCase);
                foreach (PSPropertyInfo prop in pso.Properties) result[prop.Name] = ToHashtable(prop.Value);
                return result;
            }
            IEnumerable seq = value as IEnumerable;
            if (seq != null) {
                List<object> list = new List<object>();
                foreach (object item in seq) list.Add(ToHashtable(item));
                return list.ToArray();
            }
            return value;
        }
        public static bool AreEqual(object left, object right) {
            left = Unwrap(left); right = Unwrap(right);
            if (left == null) return right == null;
            if (right == null) return false;
            string ls = left as string;
            string rs = right as string;
            if (ls != null && rs != null) return string.Equals(ls, rs, StringComparison.Ordinal);
            if (left is bool || right is bool) return (left is bool) && (right is bool) && ((bool)left == (bool)right);
            if (left is ValueType && right is ValueType) {
                if (left.GetType() == right.GetType()) return left.Equals(right);
                try { return Convert.ToDecimal(left) == Convert.ToDecimal(right); } catch { return false; }
            }
            IDictionary ld = left as IDictionary;
            IDictionary rd = right as IDictionary;
            if (ld != null && rd != null) {
                if (ld.Count != rd.Count) return false;
                foreach (DictionaryEntry entry in ld) {
                    if (!rd.Contains(entry.Key) || !AreEqual(entry.Value, rd[entry.Key])) return false;
                }
                return true;
            }
            IEnumerable le = left as IEnumerable;
            IEnumerable re = right as IEnumerable;
            if (le != null && re != null && ls == null && rs == null) {
                List<object> la = new List<object>(); foreach (object o in le) la.Add(o);
                List<object> ra = new List<object>(); foreach (object o in re) ra.Add(o);
                if (la.Count != ra.Count) return false;
                for (int i = 0; i < la.Count; i++) if (!AreEqual(la[i], ra[i])) return false;
                return true;
            }
            return left.Equals(right);
        }
        static bool ContainsIgnoreCase(List<string> list, string value) {
            for (int i = 0; i < list.Count; i++) if (string.Equals(list[i], value, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }
        static List<string> ToStringList(object value) {
            List<string> list = new List<string>();
            value = Unwrap(value);
            if (value == null) return list;
            string s = value as string;
            if (s != null) { if (!string.IsNullOrEmpty(s)) list.Add(s); return list; }
            IEnumerable seq = value as IEnumerable;
            if (seq != null) {
                foreach (object item in seq) {
                    string str = Convert.ToString(Unwrap(item));
                    if (!string.IsNullOrEmpty(str)) list.Add(str);
                }
            }
            return list;
        }
        public static Hashtable Merge(IDictionary latest, IDictionary baseline, IDictionary current) {
            Hashtable merged = new Hashtable(StringComparer.OrdinalIgnoreCase);
            if (latest != null) foreach (DictionaryEntry entry in latest) merged[Convert.ToString(entry.Key)] = entry.Value;
            if (baseline != null) {
                foreach (DictionaryEntry entry in baseline) {
                    string key = Convert.ToString(entry.Key);
                    if (current == null || !current.Contains(key)) merged.Remove(key);
                }
            }
            if (current == null) return merged;
            foreach (DictionaryEntry entry in current) {
                string key = Convert.ToString(entry.Key);
                object curVal = Unwrap(entry.Value);
                IDictionary curDict = curVal as IDictionary;
                if (curDict != null) {
                    IDictionary oldDict = baseline != null && baseline.Contains(key) ? Unwrap(baseline[key]) as IDictionary : null;
                    IDictionary diskDict = merged.Contains(key) ? Unwrap(merged[key]) as IDictionary : null;
                    merged[key] = Merge(diskDict, oldDict, curDict);
                } else {
                    bool hasBase = baseline != null && baseline.Contains(key);
                    if (!hasBase || !AreEqual(curVal, baseline[key])) {
                        if (string.Equals(key, "RecentFolders", StringComparison.OrdinalIgnoreCase)) {
                            List<string> curList = ToStringList(curVal);
                            List<string> baseList = hasBase ? ToStringList(baseline[key]) : new List<string>();
                            List<string> diskList = merged.Contains(key) ? ToStringList(merged[key]) : new List<string>();
                            List<string> removed = new List<string>();
                            foreach (string b in baseList) if (!ContainsIgnoreCase(curList, b)) removed.Add(b);
                            List<string> folders = new List<string>();
                            foreach (string f in curList) {
                                if (!ContainsIgnoreCase(removed, f) && !ContainsIgnoreCase(folders, f) && folders.Count < 12) folders.Add(f);
                            }
                            foreach (string f in diskList) {
                                if (!ContainsIgnoreCase(removed, f) && !ContainsIgnoreCase(folders, f) && folders.Count < 12) folders.Add(f);
                            }
                            merged[key] = folders.ToArray();
                        } else {
                            merged[key] = curVal;
                        }
                    }
                }
            }
            return merged;
        }
    }
}
'@ -ErrorAction Stop
}

function ConvertTo-SettingsHashtable {
    param($Value)
    Initialize-SettingsUtil
    $converted = [QBitLauncher.SettingsUtil]::ToHashtable($Value)
    if ($converted -is [System.Array]) { return ,$converted }
    return $converted
}

function New-DefaultUserSettings {
    return @{
        Theme = 'Dracula'
        QbittorrentWebUrl = 'http://localhost:8080'
        QbittorrentUsername = ''
        QbittorrentPassword = ''
        FilePreferences = @{}
        SavedSessions = @{}
        RecentFolders = @()
        LastExtractionPath = ''
        DefaultAdmin = $true
        CheckForUpdates = $true
        LastUpdateCheckUtc = ''
        WindowState = @{}
    }
}

function Protect-AppSecret {
    param([AllowEmptyString()][string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return '' }
    Add-Type -AssemblyName System.Security -ErrorAction Stop
    $bytes = [Text.Encoding]::UTF8.GetBytes($Value)
    $entropy = [Text.Encoding]::UTF8.GetBytes('qBitLauncher.settings.v1')
    try {
        $protected = [Security.Cryptography.ProtectedData]::Protect($bytes, $entropy, [Security.Cryptography.DataProtectionScope]::CurrentUser)
        return 'dpapi:v1:' + [Convert]::ToBase64String($protected)
    }
    finally { [Array]::Clear($bytes, 0, $bytes.Length) }
}

function Unprotect-AppSecret {
    param([AllowEmptyString()][string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return '' }
    if (-not $Value.StartsWith('dpapi:v1:', [StringComparison]::Ordinal)) { throw 'Unrecognized saved credential format.' }
    Add-Type -AssemblyName System.Security -ErrorAction Stop
    $entropy = [Text.Encoding]::UTF8.GetBytes('qBitLauncher.settings.v1')
    $bytes = [Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($Value.Substring(9)), $entropy, [Security.Cryptography.DataProtectionScope]::CurrentUser)
    try { return [Text.Encoding]::UTF8.GetString($bytes) }
    finally { [Array]::Clear($bytes, 0, $bytes.Length) }
}

function Get-ServiceKeyHash {
    param([string]$Value)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Value))).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

function Get-UserSettings {
    $defaults = New-DefaultUserSettings
    $Global:PasswordDecryptionFailed = $false
    $Global:ProtectedSettingsPassword = ''
    $migratePassword = $false
    if ([string]::IsNullOrWhiteSpace($Global:ConfigFile)) {
        $Global:ConfigFile = Join-Path (Get-AppDataDirectory) 'config.json'
    }
    if ([IO.File]::Exists($Global:ConfigFile)) {
        try {
            $loaded = ConvertTo-SettingsHashtable ([IO.File]::ReadAllText($Global:ConfigFile, [Text.Encoding]::UTF8) | ConvertFrom-Json)
            if ($loaded -isnot [System.Collections.IDictionary]) { throw 'Settings must be a JSON object.' }
            foreach ($key in $loaded.Keys) { $defaults[$key] = $loaded[$key] }
            if ($loaded.Contains('QbittorrentPasswordProtected') -and -not [string]::IsNullOrEmpty($loaded.QbittorrentPasswordProtected)) {
                $Global:ProtectedSettingsPassword = [string]$loaded.QbittorrentPasswordProtected
                try { $defaults.QbittorrentPassword = Unprotect-AppSecret $Global:ProtectedSettingsPassword }
                catch {
                    $Global:PasswordDecryptionFailed = $true
                    $defaults.QbittorrentPassword = ''
                    Write-LogMessage 'The saved API credential could not be decrypted for this Windows user. Re-enter it in Settings.'
                }
            }
            elseif ($loaded.Contains('QbittorrentPassword')) { $migratePassword = $true }
        }
        catch { Write-LogMessage ('Settings could not be loaded; using defaults. ' + $_.Exception.GetType().Name) }
    }
    foreach ($key in @('FilePreferences', 'WindowState', 'SavedSessions')) {
        if ($defaults[$key] -isnot [System.Collections.IDictionary]) { $defaults[$key] = @{} }
    }
    if ($null -eq $defaults.RecentFolders -or $defaults.RecentFolders -is [string]) {
        $defaults.RecentFolders = @($defaults.RecentFolders | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    }
    if ([string]::IsNullOrWhiteSpace($defaults.QbittorrentWebUrl)) { $defaults.QbittorrentWebUrl = 'http://localhost:8080' }
    $Global:UserSettings = $defaults
    $themes = Get-Variable -Name Themes -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    if ($themes -is [System.Collections.IDictionary]) {
        if (-not $themes.Contains($defaults.Theme)) { $defaults.Theme = 'Dracula' }
        $Global:ThemeSelection = $defaults.Theme
        $Global:CurrentTheme = $themes[$defaults.Theme]
    }
    $Global:SettingsBaseline = ConvertTo-SettingsHashtable $defaults
    $Global:SettingsBaselinePath = [IO.Path]::GetFullPath($Global:ConfigFile)
    if ($migratePassword) { $null = Save-UserSettings }
}

function Merge-SettingsChanges {
    param([System.Collections.IDictionary]$Latest, [System.Collections.IDictionary]$Baseline, [System.Collections.IDictionary]$Current)
    Initialize-SettingsUtil
    return [QBitLauncher.SettingsUtil]::Merge($Latest, $Baseline, $Current)
}

function Save-UserSettings {
    $mutex = $null
    $locked = $false
    $temporary = $null
    try {
        if ([string]::IsNullOrWhiteSpace($Global:ConfigFile)) { $Global:ConfigFile = Join-Path (Get-AppDataDirectory) 'config.json' }
        $path = [IO.Path]::GetFullPath($Global:ConfigFile)
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path)) | Out-Null
        $mutex = New-Object Threading.Mutex($false, ('Local\qBitLauncher.Settings.' + (Get-ServiceKeyHash $path.ToLowerInvariant())))
        try { $locked = $mutex.WaitOne(5000) }
        catch [Threading.AbandonedMutexException] { $locked = $true }
        if (-not $locked) { throw 'Settings are busy in another qBitLauncher process.' }
        if ($Global:UserSettings -isnot [System.Collections.IDictionary]) { throw 'No settings object is available.' }
        $saved = @{}
        foreach ($key in $Global:UserSettings.Keys) { $saved[$key] = $Global:UserSettings[$key] }
        $password = [string]$saved.QbittorrentPassword
        $saved.Remove('QbittorrentPassword')
        $saved.Remove('QbittorrentPasswordProtected')
        $latest = @{}
        if ([IO.File]::Exists($path)) { $latest = ConvertTo-SettingsHashtable ([IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json) }
        $hasBaseline = $Global:SettingsBaseline -is [System.Collections.IDictionary] -and $Global:SettingsBaselinePath -eq $path
        if ($hasBaseline) {
            $baseline = @{}
            foreach ($key in $Global:SettingsBaseline.Keys) { $baseline[$key] = $Global:SettingsBaseline[$key] }
            $baseline.Remove('QbittorrentPassword'); $baseline.Remove('QbittorrentPasswordProtected')
            $saved = Merge-SettingsChanges -Latest $latest -Baseline $baseline -Current $saved
        }
        $saved.Remove('QbittorrentPassword')
        if ($hasBaseline -and $password -ceq [string]$Global:SettingsBaseline.QbittorrentPassword -and $latest.Contains('QbittorrentPasswordProtected')) {
            $saved.QbittorrentPasswordProtected = $latest.QbittorrentPasswordProtected
        }
        elseif (-not [string]::IsNullOrEmpty($password)) {
            $saved.QbittorrentPasswordProtected = Protect-AppSecret $password
            $Global:PasswordDecryptionFailed = $false
        }
        elseif ($Global:PasswordDecryptionFailed -and -not [string]::IsNullOrEmpty($Global:ProtectedSettingsPassword)) {
            # Moving portable settings to a different Windows account must not erase ciphertext.
            $saved.QbittorrentPasswordProtected = $Global:ProtectedSettingsPassword
        }
        else { $saved.QbittorrentPasswordProtected = '' }
        $temporary = Join-Path ([IO.Path]::GetDirectoryName($path)) ('.qbit-settings-' + [Guid]::NewGuid().ToString('N') + '.tmp')
        [IO.File]::WriteAllText($temporary, ($saved | ConvertTo-Json -Depth 32), (New-Object Text.UTF8Encoding($false)))
        if ([IO.File]::Exists($path)) { [IO.File]::Replace($temporary, $path, [NullString]::Value) }
        else { [IO.File]::Move($temporary, $path) }
        $Global:ProtectedSettingsPassword = $saved.QbittorrentPasswordProtected
        $Global:SettingsBaseline = ConvertTo-SettingsHashtable $Global:UserSettings
        $Global:SettingsBaselinePath = $path
        return $true
    }
    catch {
        Write-LogMessage ('Settings could not be saved. ' + $_.Exception.GetType().Name)
        return $false
    }
    finally {
        if ($temporary -and [IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
        if ($locked -and $mutex) { $mutex.ReleaseMutex() }
        if ($mutex) { $mutex.Dispose() }
    }
}

function Protect-LogText {
    param([AllowEmptyString()][string]$Text)
    if ($null -eq $Text) { return '' }
    $settings = Get-Variable -Name UserSettings -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    if ($settings -is [System.Collections.IDictionary]) {
        foreach ($key in @('QbittorrentPassword', 'QbittorrentPasswordProtected', 'QbittorrentUsername')) {
            $secret = [string]$settings[$key]
            if (-not [string]::IsNullOrEmpty($secret)) { $Text = $Text.Replace($secret, '[redacted]') }
        }
    }
    $Text = [regex]::Replace($Text, '(?i)(password|token|authorization)(\s*[:=]\s*)([^\r\n,;]+)', '$1$2[redacted]')
    $Text = [regex]::Replace($Text, '(?i)(https?://)[^/@\s]+:[^/@\s]+@', '$1[redacted]@')
    return $Text
}

function Get-AppLogPath {
    $override = Get-Variable -Name LogFile -ValueOnly -ErrorAction SilentlyContinue
    if (-not [string]::IsNullOrWhiteSpace($override)) { return [IO.Path]::GetFullPath($override) }
    return Join-Path (Join-Path (Get-AppDataDirectory) 'logs') 'qBitLauncher.log'
}

function Write-LogMessage {
    param([AllowEmptyString()][string]$Message)
    $mutex = $null
    $locked = $false
    try {
        $path = Get-AppLogPath
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path)) | Out-Null
        $safeMessage = Protect-LogText $Message
        if ($safeMessage.Length -gt 32768) { $safeMessage = $safeMessage.Substring(0, 32768) + ' [truncated]' }
        $entry = [DateTime]::Now.ToString('yyyy-MM-dd HH:mm:ss.fff') + ' [' + $PID + '] ' + $safeMessage + [Environment]::NewLine
        $encoding = New-Object Text.UTF8Encoding($false)
        $maxBytes = 2MB
        $override = Get-Variable -Name LogMaxBytes -Scope Global -ValueOnly -ErrorAction SilentlyContinue
        if ($override -and [long]$override -ge 128) { $maxBytes = [long]$override }
        $mutex = New-Object Threading.Mutex($false, ('Local\qBitLauncher.Log.' + (Get-ServiceKeyHash $path.ToLowerInvariant())))
        try { $locked = $mutex.WaitOne(1500) }
        catch [Threading.AbandonedMutexException] { $locked = $true }
        if (-not $locked) { return }
        if ([IO.File]::Exists($path) -and ((Get-Item -LiteralPath $path).Length + $encoding.GetByteCount($entry)) -gt $maxBytes) {
            if ([IO.File]::Exists($path + '.3')) { [IO.File]::Delete($path + '.3') }
            for ($archive = 2; $archive -ge 1; $archive--) {
                if ([IO.File]::Exists($path + '.' + $archive)) { [IO.File]::Move($path + '.' + $archive, $path + '.' + ($archive + 1)) }
            }
            [IO.File]::Move($path, $path + '.1')
        }
        [IO.File]::AppendAllText($path, $entry, $encoding)
    }
    catch { } # Logging must never block an app action with an error dialog.
    finally {
        if ($locked -and $mutex) { $mutex.ReleaseMutex() }
        if ($mutex) { $mutex.Dispose() }
    }
}

function Get-PreferencePathKey {
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Get-NormalizedServicePath $Path).ToLowerInvariant()
}

function Get-NormalizedServicePath {
    param([Parameter(Mandatory = $true)][string]$Path)
    $fullPath = [IO.Path]::GetFullPath($Path)
    $root = [IO.Path]::GetPathRoot($fullPath)
    if ($fullPath.Length -gt $root.Length) { $fullPath = $fullPath.TrimEnd([char]92, [char]47) }
    return $fullPath
}

function Get-FilePreference {
    param([Parameter(Mandatory = $true)][string]$Path)
    $key = Get-PreferencePathKey $Path
    if ($Global:UserSettings.FilePreferences.Contains($key)) { return ConvertTo-SettingsHashtable $Global:UserSettings.FilePreferences[$key] }
    return @{}
}

function Set-FilePreference {
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][hashtable]$Preference)
    $key = Get-PreferencePathKey $Path
    $merged = Get-FilePreference $Path
    foreach ($field in $Preference.Keys) { $merged[$field] = $Preference[$field] }
    $Global:UserSettings.FilePreferences[$key] = $merged
    return Save-UserSettings
}

function Remove-FilePreference {
    param([Parameter(Mandatory = $true)][string]$Path)
    $Global:UserSettings.FilePreferences.Remove((Get-PreferencePathKey $Path))
    return Save-UserSettings
}

function Add-RecentFolder {
    param([Parameter(Mandatory = $true)][string]$Path)
    $fullPath = Get-NormalizedServicePath $Path
    $folders = New-Object System.Collections.Generic.List[string]
    $folders.Add($fullPath)
    foreach ($entry in $Global:UserSettings.RecentFolders) {
        if (-not [string]::IsNullOrWhiteSpace($entry) -and -not [string]::Equals($entry, $fullPath, [StringComparison]::OrdinalIgnoreCase) -and $folders.Count -lt 12) {
            $folders.Add($entry)
        }
    }
    $Global:UserSettings.RecentFolders = $folders.ToArray()
    return Save-UserSettings
}

function Remove-RecentFolder {
    param([Parameter(Mandatory = $true)][string]$Path)
    $Global:UserSettings.RecentFolders = @($Global:UserSettings.RecentFolders | Where-Object { -not [string]::Equals($_, $Path, [StringComparison]::OrdinalIgnoreCase) })
    return Save-UserSettings
}

function Get-LauncherSessions {
    if ($Global:UserSettings.SavedSessions -isnot [System.Collections.IDictionary]) { return }
    $sessions = foreach ($id in $Global:UserSettings.SavedSessions.Keys) {
        $entry = ConvertTo-SettingsHashtable $Global:UserSettings.SavedSessions[$id]
        if ($entry -isnot [System.Collections.IDictionary] -or -not $entry.SourcePath -or -not $entry.RootFolder) { continue }
        if (-not [IO.Path]::IsPathRooted($entry.SourcePath) -or -not [IO.Path]::IsPathRooted($entry.RootFolder)) { continue }
        $entry.Id = [string]$id
        if (-not $entry.Name) { $entry.Name = [IO.Path]::GetFileName($entry.RootFolder.TrimEnd([char]92)) }
        $entry
    }
    return $sessions | Sort-Object @{ Expression = { $_.LastOpenedUtc }; Descending = $true }, Name
}

function Get-LauncherSession {
    param([string]$Id, [string]$SourcePath, [string]$RootFolder)
    foreach ($entry in @(Get-LauncherSessions)) {
        if ($Id) { if ($entry.Id -eq $Id) { return $entry }; continue }
        if ($SourcePath -and (Get-PreferencePathKey $entry.SourcePath) -ne (Get-PreferencePathKey $SourcePath)) { continue }
        if ($RootFolder -and (Get-PreferencePathKey $entry.RootFolder) -ne (Get-PreferencePathKey $RootFolder)) { continue }
        if ($SourcePath -or $RootFolder) { return $entry }
    }
    return $null
}

function Save-LauncherSession {
    param(
        [Parameter(Mandatory = $true)][string]$SourcePath,
        [Parameter(Mandatory = $true)][string]$RootFolder,
        [string]$ArchivePath, [string]$TorrentHash, [string]$TorrentName
    )
    $source = Get-NormalizedServicePath $SourcePath; $root = Get-NormalizedServicePath $RootFolder
    $id = Get-ServiceKeyHash ((Get-PreferencePathKey $source) + "`n" + (Get-PreferencePathKey $root))
    $previous = Get-LauncherSession -Id $id
    $now = [DateTime]::UtcNow.ToString('o')
    $entry = @{
        Id = $id; SourcePath = $source; RootFolder = $root
        RunnablePath = $(if ([IO.Path]::GetExtension($source) -in @('.exe', '.bat', '.cmd')) { $source } else { '' })
        ArchivePath = $(if ($ArchivePath) { Get-NormalizedServicePath $ArchivePath } elseif ($previous) { $previous.ArchivePath } else { '' })
        TorrentHash = $(if ($TorrentHash) { $TorrentHash.Trim() } elseif ($previous) { [string]$previous.TorrentHash } else { '' })
        TorrentName = $(if ($TorrentName) { $TorrentName } elseif ($previous) { [string]$previous.TorrentName } else { '' })
        TorrentRemoved = $(if ($TorrentHash) { $false } elseif ($previous) { [bool]$previous.TorrentRemoved } else { $false })
        CreatedUtc = $(if ($previous -and $previous.CreatedUtc) { $previous.CreatedUtc } else { $now })
        LastOpenedUtc = $now
    }
    $entry.Name = if ($entry.TorrentName) { $entry.TorrentName } else { [IO.Path]::GetFileName($root.TrimEnd([char]92)) }
    if (-not $entry.Name) { $entry.Name = $root }
    if ($Global:UserSettings.SavedSessions -isnot [System.Collections.IDictionary]) { $Global:UserSettings.SavedSessions = @{} }
    $Global:UserSettings.SavedSessions[$id] = $entry
    if (-not (Save-UserSettings)) { Write-LogMessage 'The session could not be saved. Its files can still be opened manually.' }
    return $entry
}

function Remove-LauncherSession {
    param([Parameter(Mandatory = $true)][string]$Id)
    if ($Global:UserSettings.SavedSessions -is [System.Collections.IDictionary]) { $Global:UserSettings.SavedSessions.Remove($Id) }
    return Save-UserSettings
}

function Set-LauncherSessionTorrentRemoved {
    param([Parameter(Mandatory = $true)][string]$Id)
    $entry = Get-LauncherSession -Id $Id
    if (-not $entry) { return }
    $entry.TorrentHash = ''; $entry.TorrentRemoved = $true
    $Global:UserSettings.SavedSessions[$Id] = $entry
    if (-not (Save-UserSettings)) { Write-LogMessage 'The torrent was removed, but its saved session could not be updated.' }
}

function Get-LauncherSessionRequest {
    param([Parameter(Mandatory = $true)][string]$Id)
    $entry = Get-LauncherSession -Id $Id
    if (-not $entry) { throw 'This saved session is no longer available. Select another session or open its folder manually.' }
    if (-not (Test-Path -LiteralPath $entry.RootFolder -PathType Container)) {
        throw "The saved game folder has moved or was deleted:`n$($entry.RootFolder)`n`nChoose its new location manually, or forget this session."
    }
    if ($entry.RunnablePath -and -not (Test-Path -LiteralPath $entry.RunnablePath -PathType Leaf)) { throw "The saved application has moved or was deleted:`n$($entry.RunnablePath)" }
    return $entry
}

function New-WorkflowLock {
    param([Parameter(Mandatory = $true)][string]$Key)
    # Only the same source is exclusive. Different games never share a slot.
    $directory = Join-Path (Get-AppDataDirectory) 'workflows'
    [IO.Directory]::CreateDirectory($directory) | Out-Null
    $normalizedKey = $Key.Trim().ToLowerInvariant()
    if ([IO.Path]::IsPathRooted($Key)) { $normalizedKey = Get-PreferencePathKey $Key }
    $lockPath = Join-Path $directory ((Get-ServiceKeyHash $normalizedKey) + '.lock')
    $lock = [pscustomobject]@{ Duplicate = $false; Handle = $null; IsDisposed = $false }
    try { $lock.Handle = [IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None) }
    catch [IO.IOException] { $lock.Duplicate = $true }
    return $lock
}

function Exit-WorkflowLock {
    param([AllowNull()]$Lock)
    if ($null -eq $Lock -or $Lock.IsDisposed) { return }
    if ($Lock.Handle) { $Lock.Handle.Dispose(); $Lock.Handle = $null }
    $Lock.IsDisposed = $true
    # Keep the empty file: removing its path could race the next owner.
}
