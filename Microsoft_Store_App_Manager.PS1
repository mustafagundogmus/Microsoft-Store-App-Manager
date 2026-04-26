#Requires -Version 5.1
<#
.SYNOPSIS
    Microsoft Store App Manager 1.7.1 - WPF Edition
.DESCRIPTION
    WPF (XAML) tabanlı modern arayüz. İş mantığı fonksiyonları (Get-StorePackages,
    Invoke-Installation vb.) orijinal "Microsoft_Store_App_Manager.PS1" dosyasından
    dot-source ile yüklenebilir (aşağıdaki $UseOriginalBusinessLogic bayrağı ile).
.NOTES
    Requires: PowerShell 5.1+ (Windows PowerShell veya 7 on Windows)
    UI: WPF (PresentationFramework)
#>

# ── DPI Awareness ───────────────────────────────────────────────────
Add-Type -TypeDefinition @'
using System.Runtime.InteropServices;
public class DpiHelper {
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("shcore.dll")] public static extern int SetProcessDpiAwareness(int value);
}
'@ -ErrorAction SilentlyContinue
try { [void][DpiHelper]::SetProcessDpiAwareness(2) } catch { try { [void][DpiHelper]::SetProcessDPIAware() } catch {} }

# ── WPF Assemblies ──────────────────────────────────────────────────
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Xaml
Add-Type -AssemblyName System.Windows.Forms   # sadece MessageBox/Folder dialog için

# ── Ayarlar ─────────────────────────────────────────────────────────
$script:Lang = 'EN'          # 'EN' veya 'TR'
$script:SettingsFile = Join-Path $env:APPDATA 'StoreAppManager\settings.json'

function Load-AppSettings {
    $defaults = @{
        DownloadFolder = Join-Path $env:USERPROFILE 'Downloads\StorePackages'
        Lang           = 'EN'
        Theme          = 'Dark'
        DefaultArch    = 'x64'
        DefaultRing    = 'Retail'
    }

    # Diagnostic log (kullanıcı LocalAppData içine)
    $logDir  = Join-Path $env:LOCALAPPDATA 'StoreAppManager'
    $logFile = Join-Path $logDir 'settings.log'
    try { if (-not (Test-Path $logDir)) { New-Item -Path $logDir -ItemType Directory -Force | Out-Null } } catch {}

    try {
        $now = Get-Date
        $msg = "[{0}] Load-AppSettings started. SettingsFile: {1}" -f $now, $script:SettingsFile
        Add-Content -Path $logFile -Value $msg
    } catch {}

    if (Test-Path $script:SettingsFile) {
        try {
            $raw = Get-Content $script:SettingsFile -Raw -Encoding UTF8
            try {
                $now = Get-Date
                $msg = "[{0}] Found settings file, size={1} bytes" -f $now, ($raw.Length)
                Add-Content -Path $logFile -Value $msg
            } catch {}
            $json = $raw | ConvertFrom-Json
            try {
                $now = Get-Date
                $msg = "[{0}] Parsed JSON: {1}" -f $now, ($json | ConvertTo-Json -Depth 3)
                Add-Content -Path $logFile -Value $msg
            } catch {}

            # Önemli: keys snapshot al, böylece orijinal koleksiyon döngü sırasında değişse bile hata olmaz
            $keysSnapshot = @($defaults.Keys)

            foreach ($key in $keysSnapshot) {
                try {
                    if ($json.PSObject.Properties.Name -contains $key -and -not [string]::IsNullOrWhiteSpace($json.$key)) {
                        $defaults[$key] = $json.$key
                    }
                } catch {
                    # Tek bir anahtarda hata olursa tüm yükleme bozulmasın; logla
                    $e = $_.Exception.Message
                    Add-Content -Path $logFile -Value ("[{0}] Error applying key {1}: {2}" -f (Get-Date), $key, $e)
                }
            }
        } catch {
            $err = $_.Exception.Message
            try {
                $now = Get-Date
                $msg = "[{0}] Error loading settings: {1}" -f $now, $err
                Add-Content -Path $logFile -Value $msg
            } catch {}
            try { [System.Windows.Forms.MessageBox]::Show("Ayarlar yüklenemedi:`n$err`nDosya: $script:SettingsFile", "Ayar Yükleme Hatası", 'OK', 'Error') } catch {}
        }
    } else {
        try {
            $now = Get-Date
            $msg = "[{0}] Settings file not found: {1}" -f $now, $script:SettingsFile
            Add-Content -Path $logFile -Value $msg
        } catch {}
    }
    return $defaults
}



function Save-AppSettings {
    try {
        $dir = Split-Path $script:SettingsFile
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        @{
            DownloadFolder = $script:DownloadFolder
            Lang           = $script:Lang
            Theme          = $script:CurrentTheme
            DefaultArch    = if ($script:AppSettings.DefaultArch) { $script:AppSettings.DefaultArch } elseif ($cmbArch -and $cmbArch.SelectedItem) { $cmbArch.SelectedItem.Content } else { 'x64' }
            DefaultRing    = if ($script:AppSettings.DefaultRing) { $script:AppSettings.DefaultRing } elseif ($cmbRing -and $cmbRing.SelectedItem) { $cmbRing.SelectedItem.Content } else { 'Retail' }
        } | ConvertTo-Json | Set-Content $script:SettingsFile -Encoding UTF8
    } catch {}
}

# Ayarları yükle
$script:AppSettings = Load-AppSettings
$script:Lang           = $script:AppSettings.Lang
$script:DownloadFolder = $script:AppSettings.DownloadFolder
if (-not (Test-Path $script:DownloadFolder)) {
    New-Item -ItemType Directory -Path $script:DownloadFolder -Force | Out-Null
}

# Orijinal dosyadaki iş mantığı fonksiyonlarını kullanmak istersen:
#   $UseOriginalBusinessLogic = $true  yapıp aşağıdaki yolu düzenle.
$UseOriginalBusinessLogic = $false
$OriginalScriptPath = Join-Path $PSScriptRoot 'Microsoft_Store_App_Manager.PS1'

if ($UseOriginalBusinessLogic -and (Test-Path $OriginalScriptPath)) {
    # Orijinal .PS1 dosyasının form oluşturan kısmını çalıştırmadan sadece
    # fonksiyonları dot-source etmek için kullanıcı orijinal scripti
    # ihtiyaca göre uyarlamalıdır. Varsayılan olarak kapalı.
    . $OriginalScriptPath
}

# ── Lokalizasyon sözlüğü ────────────────────────────────────────────
$script:Strings = @{
    EN = @{
        AppTitle       = 'Microsoft Store App Manager 1.7.1'
        NavFetch       = 'Fetch Packages'
        NavInstalled   = 'Installed Apps'
        NavDownloads   = 'Downloads'
        NavSettings    = 'Settings'
        NavHistory     = 'History'
        PageFetch      = 'Query Store Packages'
        PageFetchSub   = 'Paste a Microsoft Store URL, Product ID or Package Family Name'
        PageInstalled  = 'Installed Apps'
        PageInstSub    = 'Locally installed MSIX / APPX packages'
        PageDownloads  = 'Downloads'
        PageDlSub      = 'Previously downloaded package files'
        PageSettings   = 'Settings'
        PageSetSub     = 'Application preferences and defaults'
        PageHistory    = 'History'
        PageHistSub    = 'Recent fetch and install history'
        LblUrl         = 'Microsoft Store URL or Product ID (optional)'
        LblFieldPackage = 'Package Name / Product ID'
        LblFieldArch    = 'Architecture'
        LblFieldRing    = 'Release Ring'
        BtnFetch       = 'Fetch'
        BtnSelectAll   = 'Select All'
        BtnDeselectAll = 'Deselect All'
        BtnDownloadAll = 'Download All'
        BtnBrowse      = 'Import Local Files'
        BtnClear       = 'Clear List'
        BtnReset       = 'Reset'
        BtnDownload    = 'Download Selected'
        BtnInstall     = 'Install Apps'
        BtnOpenFolder  = 'Open Download Folder'
        StatusReady    = 'Ready'
        StatusFetch    = 'Fetching package information...'
        StatusNoUrl    = 'Please enter a URL or Product ID.'
        BtnLang        = 'TR'
        LblConn        = 'Connected'
        # Installed Apps tab
        BtnUninstallSelected = 'Uninstall Selected'
        BtnUpdateSelected    = 'Update Selected'
        BtnRescan            = 'Rescan'
        ChkSelectAllInst     = 'Select All'
        ChkShowSystemApps    = 'Show system apps'
        LblRing              = 'Ring:'
        LblInstall           = 'Install:'
        RadAllUsers          = 'All Users'
        RadCurrentUser       = 'Current User'
        ColApplication       = 'Application'
        ColInstalled         = 'Installed'
        ColStore             = 'Store'
        ColStatus            = 'Status'
        ColVersion           = 'Version'
        ColSize              = 'Size'
        ColPackage           = 'Package'
        # Context Menus
        CtxCopyName          = 'Copy File Name'
        CtxCopyVersion       = 'Copy Version'
        CtxCopyUrl           = 'Copy Download URL'
        CtxCopyStoreId       = 'Copy Store ID'
        CtxSelectVer         = 'Select Version...'
        CtxFileInfo          = 'File Information...'
        CtxOpenUrl           = 'Open URL in Browser'
        CtxOpenStore         = 'Open in Microsoft Store'
        CtxOpenFolder        = 'Open Download Folder'
        CtxToggle            = 'Select / Deselect'
        CtxInstUninstall     = 'Uninstall Application'
        CtxInstCopyPfn       = 'Copy PackageFamilyName'
        CtxInstCopyName      = 'Copy Name'
        CtxInstCopyVer       = 'Copy Installed Version'
        CtxInstOpenStore     = 'Open in Microsoft Store'
        CtxInstOpenFolder    = 'Open Install Folder'
        # Status badges
        BadgeLatest          = 'LATEST'
        BadgeDep             = 'DEP'
        BadgeOlder           = 'OLDER'
        BadgeUpToDate        = 'UP TO DATE'
        BadgeUpdateAvailable = 'UPDATE AVAILABLE'
        BadgeAhead           = 'AHEAD'
        BadgeChecking        = 'CHECKING'
        BadgeSystem          = 'SYSTEM'
        BadgeNA              = 'N/A'
        BadgeUnknown         = 'UNKNOWN'
        BadgeReady           = 'READY'
        BadgeQueued          = 'QUEUED'
        BadgeExists          = 'EXISTS'
        BadgeComplete        = 'COMPLETE'
        # Status bar
        StatusAppsFound      = '{0} apps found'
        StatusUpdatesAvail   = '{0} update(s) available'
        StatusFetching       = '[{0}/{1}] Fetching Store versions...'
        StatusDoneSummary    = 'Done ({0} up-to-date, {1} updates, {2} N/A)'
        StatusCheckComplete  = 'Store version check complete. {0} update(s) available.'
        StatusInstFound      = '{0} installed app(s) found - fetching Store versions...'
        StatusScanning       = 'Scanning...'
        # Settings tab
        SetGeneral           = 'GENERAL'
        SetDownloads         = 'DOWNLOADS'
        SetAbout             = 'ABOUT'
        SetLangLabel         = 'Language'
        SetLangSub           = 'UI display language'
        SetThemeLabel        = 'Theme'
        SetThemeSub          = 'Dark / Light appearance'
        SetDlFolderLabel     = 'Default Download Folder'
        SetArchLabel         = 'Architecture'
        SetArchSub           = 'Default package architecture'
        SetRingLabel         = 'Default Ring'
        SetRingSub           = 'Store release ring'
        SetApplyBtn          = 'Apply Settings'
        SetRuntimeLabel      = 'RUNTIME'
        SetTargetOSLabel     = 'TARGET OS'
        # Dialog buttons
        DlgOK                = 'OK'
        DlgCancel            = 'Cancel'
        DlgYes               = 'Yes'
        DlgNo                = 'No'
        BtnChangeDlFolder    = 'Change'
        # Downloads tab
        DlOverallProgress    = 'OVERALL PROGRESS'
        DlSpeed              = 'SPEED'
        DlETA                = 'ETA'
        DlQueued             = 'QUEUED'
        DlInstallerLog       = 'INSTALLER LOG'
        DlNoActivity         = 'No activity yet.'
        # History tab columns
        ColTime              = 'Time'
        ColResult            = 'Result'
        # Misc
        BtnCancelDownload    = 'Cancel Download'
        BtnCancelling        = 'Cancelling...'
        StatusUpdateQueue    = 'Update {0}/{1}: fetching {2}...'
        StatusUpdateQueueDone = 'Update queue complete: {0}/{1} processed'
        StatusUpdateQueueFinished = 'Update queue finished.'
        StatusUpdateQueueProcessed = 'Processed: {0}/{1}'
        UpdateQueueTitle     = 'Updates complete'
        UpdateQueueConfirmMsg = 'Queue {0} app(s) for update via the Fetch tab?'
        UpdateQueueConfirmSub = 'Each app will be fetched, downloaded and installed in sequence.'
        UpdateQueueDetail    = '- {0} ({1} -> {2})'
        UpdateQueueTitle2    = 'Update Selected'
        NoSelectionTitle     = 'No selection'
        NoSelectionMsg       = 'No apps selected. Check the boxes next to apps marked "{0}" first.'
        NoSelectionUninstall = 'No apps selected. Check the boxes next to apps you want to remove first.'
        AdminTitle           = 'Admin privileges recommended'
        AdminMsgUpdate       = "Removing for ALL users requires Administrator.

Without admin rights only current-user install will be removed."
        AdminContinue        = 'Continue anyway?'
        AdminMsgInstall      = "Installation works best when running as Administrator.

Without admin rights only 'current user' installation will work."
        UninstallTitle       = 'Uninstall Application'
        UninstallMsg         = "'{0}' will be completely removed from your computer."
        UninstallPFN         = 'PackageFamilyName: {0}'
        UninstallSelectedTitle = 'Uninstall Selected'
        UninstallSelectedMsg = 'Uninstall {0} app(s)? This action cannot be undone.'
        UninstallResultTitle = 'Uninstall Result'
        UninstallResultMsg   = 'Uninstall complete.'
        UninstallSuccess     = 'Succeeded: {0}'
        UninstallFailed      = 'Failed: {0}'
        InstallResultTitle   = 'Install Result'
        InstallResultSuccess = 'Successfully installed {0} package(s).'
        InstallResultIssues  = 'Installation completed with issues.'
        InstallResultDetails = "Succeeded: {0}
Failed: {1}

Check the list for details."
        MissingDepsTitle     = 'Missing Dependencies'
        MissingDepsMsg       = "Package '{0}' requires missing dependencies. Install anyway?"
        NoPackagesTitle      = 'No packages'
        NoPackagesMsg        = 'No installable packages found.'
        NoPackagesDetails    = "Looked for .appx / .msix / .appxbundle / .msixbundle / .exe / .msi in:
{0}"
        FileInfoTitle        = 'File Information'
        FileInfoMsg          = 'Package details:'
        SelectVerMsg         = 'Select Version dialog - plug in original logic.'
        DlFolderNotFound     = 'Download folder not found: {0}'
    }
    TR = @{
        AppTitle       = 'Microsoft Store Uygulama Yöneticisi 1.7.1'
        NavFetch       = 'Uygulama İndir'
        NavInstalled   = 'Yüklü Uygulamalar'
        NavDownloads   = 'İndirilenler'
        NavSettings    = 'Ayarlar'
        NavHistory     = 'Geçmiş'
        PageFetch      = 'Store Paketlerini Getir'
        PageFetchSub   = 'Microsoft Store URL, Ürün Kimliği veya Paket Aile Adı yapıştırın'
        PageInstalled  = 'Yüklü Uygulamalar'
        PageInstSub    = 'Yerel olarak yüklü MSIX / APPX paketleri'
        PageDownloads  = 'İndirilenler'
        PageDlSub      = 'Daha önce indirilen paket dosyaları'
        PageSettings   = 'Ayarlar'
        PageSetSub     = 'Uygulama tercihleri ve varsayılanlar'
        PageHistory    = 'Geçmiş'
        PageHistSub    = 'Son paket getirme ve yükleme geçmişi'
        LblUrl         = 'Microsoft Store bağlantısı veya Ürün Kimliği (isteğe bağlı)'
        LblFieldPackage = 'Paket Adı / Ürün Kimliği'
        LblFieldArch    = 'Mimari'
        LblFieldRing    = 'Yayın Kanalı'
        BtnFetch       = 'Getir'
        BtnSelectAll   = 'Tümünü Seç'
        BtnDeselectAll = 'Seçimi Kaldır'
        BtnDownloadAll = 'Tümünü İndir'
        BtnBrowse      = 'Paketlere Gözat'
        BtnClear       = 'Listeyi Temizle'
        BtnReset       = 'Sıfırla'
        BtnDownload    = 'Seçileni İndir'
        BtnInstall     = 'Uygulamaları Kur'
        BtnOpenFolder  = 'İndirme Klasörünü Aç'
        StatusReady    = 'Hazır'
        StatusFetch    = 'Paket bilgileri alınıyor...'
        StatusNoUrl    = 'Lütfen geçerli bir bağlantı veya kimlik girin.'
        BtnLang        = 'EN'
        LblConn        = 'Bağlı'
        # Yüklü Uygulamalar sekmesi
        BtnUninstallSelected = 'Seçileni Kaldır'
        BtnUpdateSelected    = 'Seçileni Güncelle'
        BtnRescan            = 'Yeniden Tara'
        ChkSelectAllInst     = 'Tümünü Seç'
        ChkShowSystemApps    = 'Sistem uygulamalarını göster'
        LblRing              = 'Kanal:'
        LblInstall           = 'Kurulum:'
        RadAllUsers          = 'Tüm Kullanıcılar'
        RadCurrentUser       = 'Mevcut Kullanıcı'
        ColApplication       = 'Uygulama'
        ColInstalled         = 'Yüklü'
        ColStore             = 'Mağaza'
        ColStatus            = 'Durum'
        ColVersion           = 'Sürüm'
        ColSize              = 'Boyut'
        ColPackage           = 'Paket'
        # Context Menus
        CtxCopyName          = 'Dosya Adını Kopyala'
        CtxCopyVersion       = 'Sürüm Bilgisini Kopyala'
        CtxCopyUrl           = 'İndirme Bağlantısını Kopyala'
        CtxCopyStoreId       = 'Mağaza Kimliğini Kopyala'
        CtxSelectVer         = 'Sürüm Seç...'
        CtxFileInfo          = 'Dosya Ayrıntıları...'
        CtxOpenUrl           = 'Tarayıcıda Aç'
        CtxOpenStore         = 'Microsoft Store Uygulamasında Aç'
        CtxOpenFolder        = 'İndirme Klasörünü Aç'
        CtxToggle            = 'Seç / Seçimi Kaldır'
        CtxInstUninstall     = 'Uygulamayı Kaldır'
        CtxInstCopyPfn       = 'Paket Aile Adını (PFN) Kopyala'
        CtxInstCopyName      = 'Uygulama Adını Kopyala'
        CtxInstCopyVer       = 'Yüklü Sürümü Kopyala'
        CtxInstOpenStore     = 'Microsoft Store Uygulamasında Aç'
        CtxInstOpenFolder    = 'Dosya Konumunu Aç'
        # Status badge'leri
        BadgeLatest          = 'LATEST'
        BadgeDep             = 'DEP'
        BadgeOlder           = 'OLDER'
        BadgeUpToDate        = 'GÜNCEL'
        BadgeUpdateAvailable = 'GÜNCELLEME VAR'
        BadgeAhead           = 'İLERİDE'
        BadgeChecking        = 'KONTROL EDİLİYOR'
        BadgeSystem          = 'SİSTEM'
        BadgeNA              = 'YOK'
        BadgeUnknown         = 'BİLİNMİYOR'
        BadgeReady           = 'HAZIR'
        BadgeQueued          = 'KUYRUKTA'
        BadgeExists          = 'MEVCUT'
        BadgeComplete        = 'TAMAMLANDI'
        # Durum çubuğu
        StatusAppsFound      = '{0} uygulama bulundu'
        StatusUpdatesAvail   = '{0} güncelleme mevcut'
        StatusFetching       = '[{0}/{1}] Mağaza sürümleri alınıyor...'
        StatusDoneSummary    = 'Tamamlandı ({0} güncel, {1} güncelleme, {2} yok)'
        StatusCheckComplete  = 'Mağaza sürüm kontrolü tamamlandı. {0} güncelleme mevcut.'
        StatusInstFound      = '{0} yüklü uygulama bulundu - Mağaza sürümleri alınıyor...'
        StatusScanning       = 'Taranıyor...'
        # Ayarlar sekmesi
        SetGeneral           = 'GENEL'
        SetDownloads         = 'İNDİRMELER'
        SetAbout             = 'HAKKINDA'
        SetLangLabel         = 'Dil'
        SetLangSub           = 'Arayüz dili'
        SetThemeLabel        = 'Tema'
        SetThemeSub          = 'Koyu / Açık görünüm'
        SetDlFolderLabel     = 'Varsayılan İndirme Klasörü'
        SetArchLabel         = 'Mimari'
        SetArchSub           = 'Varsayılan paket mimarisi'
        SetRingLabel         = 'Varsayılan Kanal'
        SetRingSub           = 'Store yayın kanalı'
        SetApplyBtn          = 'Ayarları Uygula'
        SetRuntimeLabel      = 'ÇALIŞMA ORTAMI'
        SetTargetOSLabel     = 'HEDEF İŞLETİM SİSTEMİ'
        # Dialog butonları
        DlgOK                = 'Tamam'
        DlgCancel            = 'İptal'
        DlgYes               = 'Evet'
        DlgNo                = 'Hayır'
        BtnChangeDlFolder    = 'Değiştir'
        # İndirilenler sekmesi
        DlOverallProgress    = 'GENEL İLERLEME'
        DlSpeed              = 'HIZ'
        DlETA                = 'KALAN SÜRE'
        DlQueued             = 'KUYRUK'
        DlInstallerLog       = 'KURULUM KAYDI'
        DlNoActivity         = 'Henüz işlem yok.'
        # Geçmiş sekmesi sütunları
        ColTime              = 'Saat'
        ColResult            = 'Sonuç'
        # Çeşitli
        BtnCancelDownload    = 'İndirmeyi Durdur'
        BtnCancelling        = 'Durduruluyor...'
        StatusUpdateQueue    = 'Güncelleme {0}/{1}: {2} alınıyor...'
        StatusUpdateQueueDone = 'Güncelleme kuyruğu tamamlandı: {0}/{1} işlendi'
        StatusUpdateQueueFinished = 'Güncelleme kuyruğu bitti.'
        StatusUpdateQueueProcessed = 'İşlenen: {0}/{1}'
        UpdateQueueTitle     = 'Güncellemeler tamamlandı'
        UpdateQueueConfirmMsg = '{0} uygulamayı güncelleme kuyruğuna al?'
        UpdateQueueConfirmSub = 'Her uygulama sırayla indirilip kurulacak.'
        UpdateQueueDetail    = '- {0} ({1} -> {2})'
        UpdateQueueTitle2    = 'Seçileni Güncelle'
        NoSelectionTitle     = 'Seçim yok'
        NoSelectionMsg       = 'Seçili uygulama yok. Önce "{0}" olarak işaretli uygulamaları seçin.'
        NoSelectionUninstall = 'Seçili uygulama yok. Kaldırmak istediğiniz uygulamaları işaretleyin.'
        AdminTitle           = 'Yönetici yetkisi önerilir'
        AdminMsgUpdate       = "TÜM kullanıcılardan kaldırmak için Yönetici gerekir.

Yönetici olmadan yalnızca mevcut kullanıcı kurulumu kaldırılır."
        AdminContinue        = 'Yine de devam et?'
        AdminMsgInstall      = "Kurulum Yönetici olarak çalışıldığında en iyi çalışır.

Yönetici olmadan yalnızca 'mevcut kullanıcı' kurulumu çalışır."
        UninstallTitle       = 'Uygulamayı Kaldır'
        UninstallMsg         = "'{0}' bilgisayarınızdan tamamen kaldırılacak."
        UninstallPFN         = 'PaketAileAdı: {0}'
        UninstallSelectedTitle = 'Seçileni Kaldır'
        UninstallSelectedMsg = '{0} uygulama kaldırılsın mı? Bu işlem geri alınamaz.'
        UninstallResultTitle = 'Kaldırma Sonucu'
        UninstallResultMsg   = 'Kaldırma işlemi tamamlandı.'
        UninstallSuccess     = 'Başarılı: {0}'
        UninstallFailed      = 'Başarısız: {0}'
        InstallResultTitle   = 'Kurulum Sonucu'
        InstallResultSuccess = '{0} paket başarıyla kuruldu.'
        InstallResultIssues  = 'Kurulum sorunlarla tamamlandı.'
        InstallResultDetails = "Başarılı: {0}
Başarısız: {1}

Ayrıntılar için listeyi kontrol edin."
        MissingDepsTitle     = 'Eksik Bağımlılıklar'
        MissingDepsMsg       = "'{0}' paketi eksik bağımlılıklar gerektiriyor. Yine de kur?"
        NoPackagesTitle      = 'Paket yok'
        NoPackagesMsg        = 'Kurulabilir paket bulunamadı.'
        NoPackagesDetails    = ".appx / .msix / .appxbundle / .msixbundle / .exe / .msi arandı:
{0}"
        FileInfoTitle        = 'Dosya Bilgisi'
        FileInfoMsg          = 'Paket ayrıntıları:'
        SelectVerMsg         = 'Sürüm seçimi - orijinal mantık eklenecek.'
        DlFolderNotFound     = 'İndirme klasörü bulunamadı: {0}'
    }
}
function T($key) { $script:Strings[$script:Lang][$key] }

# ── Veri modeli: PackageItem (DataGrid için) ────────────────────────
Add-Type -ReferencedAssemblies PresentationFramework, PresentationCore, WindowsBase, System.Xaml -TypeDefinition @"
using System;
using System.ComponentModel;
using System.Windows.Media;

public class PackageItem : INotifyPropertyChanged {
    public event PropertyChangedEventHandler PropertyChanged;
    private void OnChanged(string name) {
        if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs(name));
    }

    private bool _isChecked;
    public bool IsChecked { get { return _isChecked; } set { _isChecked = value; OnChanged("IsChecked"); } }

    private string _fileName;
    public string FileName { get { return _fileName; } set { _fileName = value; OnChanged("FileName"); } }

    private string _version;
    public string Version { get { return _version; } set { _version = value; OnChanged("Version"); } }

    private string _sizeText;
    public string SizeText { get { return _sizeText; } set { _sizeText = value; OnChanged("SizeText"); } }

    private string _status;
    public string Status { get { return _status; } set { _status = value; OnChanged("Status"); } }

    private Brush _statusBg;
    public Brush StatusBg { get { return _statusBg; } set { _statusBg = value; OnChanged("StatusBg"); } }

    private Brush _statusFg;
    public Brush StatusFg { get { return _statusFg; } set { _statusFg = value; OnChanged("StatusFg"); } }

    private Brush _rowFg;
    public Brush RowFg { get { return _rowFg; } set { _rowFg = value; OnChanged("RowFg"); } }

    public string Url { get; set; }
    public string StoreId { get; set; }
    public long SizeBytes { get; set; }
}
"@ -ErrorAction SilentlyContinue

# ── Win32 interop: WindowStyle=None pencerelerin maximize'da
# görev çubuğunu örtmesini önlemek için WM_GETMINMAXINFO mesajını yakalayan helper
Add-Type -ReferencedAssemblies PresentationFramework, PresentationCore, WindowsBase, System.Xaml -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;

public static class MaximizeHelper {
    private const int WM_GETMINMAXINFO = 0x0024;
    private const uint MONITOR_DEFAULTTONEAREST = 0x00000002;

    [StructLayout(LayoutKind.Sequential)]
    public struct POINT { public int X; public int Y; }

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT { public int Left, Top, Right, Bottom; }

    [StructLayout(LayoutKind.Sequential)]
    public struct MINMAXINFO {
        public POINT ptReserved;
        public POINT ptMaxSize;
        public POINT ptMaxPosition;
        public POINT ptMinTrackSize;
        public POINT ptMaxTrackSize;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
    public struct MONITORINFO {
        public int cbSize;
        public RECT rcMonitor;
        public RECT rcWork;
        public uint dwFlags;
    }

    [DllImport("user32.dll")]
    private static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);

    [DllImport("user32.dll")]
    private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);

    public static void Hook(Window window) {
        var helper = new WindowInteropHelper(window);
        var src = HwndSource.FromHwnd(helper.EnsureHandle());
        if (src != null) {
            src.AddHook(WndProc);
        }
    }

    private static IntPtr WndProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled) {
        if (msg == WM_GETMINMAXINFO) {
            MINMAXINFO mmi = (MINMAXINFO)Marshal.PtrToStructure(lParam, typeof(MINMAXINFO));
            IntPtr monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
            if (monitor != IntPtr.Zero) {
                MONITORINFO mi = new MONITORINFO();
                mi.cbSize = Marshal.SizeOf(typeof(MONITORINFO));
                if (GetMonitorInfo(monitor, ref mi)) {
                    RECT work = mi.rcWork;
                    RECT mon  = mi.rcMonitor;
                    mmi.ptMaxPosition.X = Math.Abs(work.Left - mon.Left);
                    mmi.ptMaxPosition.Y = Math.Abs(work.Top  - mon.Top);
                    mmi.ptMaxSize.X     = Math.Abs(work.Right  - work.Left);
                    mmi.ptMaxSize.Y     = Math.Abs(work.Bottom - work.Top);
                    mmi.ptMaxTrackSize.X = mmi.ptMaxSize.X;
                    mmi.ptMaxTrackSize.Y = mmi.ptMaxSize.Y;
                    Marshal.StructureToPtr(mmi, lParam, true);
                }
            }
        }
        return IntPtr.Zero;
    }
}
"@ -ErrorAction SilentlyContinue

# ── XAML (test.xaml içeriği - PowerShell uyumlu) ────────────────────
[xml]$xaml = @'
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    Title="Microsoft Store App Manager 1.7.1"
    Height="520" Width="840" MinHeight="450" MinWidth="700"
    Background="Transparent"
    WindowStartupLocation="CenterScreen"
    WindowStyle="None"
    ResizeMode="CanResize"
    AllowsTransparency="False"
    FontFamily="Segoe UI">

  <Window.Resources>
    <SolidColorBrush x:Key="AccentBrush"   Color="#F59E0B"/>
    <SolidColorBrush x:Key="AccentHover"   Color="#D97706"/>
    <SolidColorBrush x:Key="AccentPress"   Color="#B45309"/>
    <SolidColorBrush x:Key="SurfaceBrush"  Color="#18181B"/>
    <SolidColorBrush x:Key="SidebarBrush"  Color="#09090B"/>
    <SolidColorBrush x:Key="CardBrush"     Color="#14141A"/>
    <SolidColorBrush x:Key="ListBrush"     Color="#0E0E13"/>
    <SolidColorBrush x:Key="TextPrimary"   Color="#F4F4F5"/>
    <SolidColorBrush x:Key="TextSecondary" Color="#A1A1AA"/>
    <SolidColorBrush x:Key="TextDisabled"  Color="#52525B"/>
    <SolidColorBrush x:Key="RowAlt"        Color="#11111A"/>
    <SolidColorBrush x:Key="BorderColor"   Color="#27272A"/>
    <!-- Theme aware brush'lar (inline hardcoded renklerin yerine) -->
    <SolidColorBrush x:Key="InputBg"       Color="#0E0E13"/>
    <SolidColorBrush x:Key="InputBorder"   Color="#3F3F46"/>
    <SolidColorBrush x:Key="HeaderBg"      Color="#0B0B0F"/>
    <SolidColorBrush x:Key="MenuBg"        Color="#18181B"/>
    <SolidColorBrush x:Key="MenuHover"     Color="#2A2A33"/>

    <!-- ==================== Custom Title Bar Button Styles ==================== -->
    <Style x:Key="TitleBarButton" TargetType="Button">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Foreground" Value="{DynamicResource TextPrimary}"/>
      <Setter Property="Width" Value="46"/>
      <Setter Property="Height" Value="32"/>
      <Setter Property="FontFamily" Value="Segoe MDL2 Assets"/>
      <Setter Property="FontSize" Value="10"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="{TemplateBinding Background}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource MenuHover}"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource MenuHover}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="TitleBarCloseButton" TargetType="Button" BasedOn="{StaticResource TitleBarButton}">
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter Property="Background" Value="#E81123"/>
          <Setter Property="Foreground" Value="White"/>
        </Trigger>
      </Style.Triggers>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="{TemplateBinding Background}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="#E81123"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="bd" Property="Background" Value="#C10E1F"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- ==================== ContextMenu + MenuItem (Dark Theme) ==================== -->
    <Style TargetType="ContextMenu">
      <Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource InputBorder}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Foreground" Value="{DynamicResource TextPrimary}"/>
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="Padding" Value="2"/>
      <Setter Property="SnapsToDevicePixels" Value="True"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ContextMenu">
            <Border Background="{TemplateBinding Background}"
                    BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}"
                    CornerRadius="6" Padding="2">
              <StackPanel IsItemsHost="True" KeyboardNavigation.DirectionalNavigation="Cycle"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="MenuItem">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Foreground" Value="{DynamicResource TextPrimary}"/>
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="Padding" Value="10,6"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="SnapsToDevicePixels" Value="True"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="MenuItem">
            <Border x:Name="mb" Background="{TemplateBinding Background}"
                    Padding="{TemplateBinding Padding}" CornerRadius="4" Margin="1">
              <Grid>
                <Grid.ColumnDefinitions>
                  <ColumnDefinition Width="*"/>
                  <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <ContentPresenter Grid.Column="0"
                                  Content="{TemplateBinding Header}"
                                  ContentSource="Header"
                                  VerticalAlignment="Center"
                                  HorizontalAlignment="Left"
                                  TextElement.Foreground="{TemplateBinding Foreground}"
                                  TextElement.FontSize="{TemplateBinding FontSize}"
                                  TextElement.FontWeight="{TemplateBinding FontWeight}"/>
                <TextBlock Grid.Column="1"
                           Text="{TemplateBinding InputGestureText}"
                           Foreground="#71717A"
                           VerticalAlignment="Center" Margin="16,0,0,0"/>
              </Grid>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsHighlighted" Value="True">
                <Setter TargetName="mb" Property="Background" Value="{DynamicResource MenuHover}"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter Property="Foreground" Value="{DynamicResource TextDisabled}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="Separator">
      <Setter Property="Background" Value="{DynamicResource InputBorder}"/>
      <Setter Property="Margin" Value="6,4"/>
      <Setter Property="Height" Value="1"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Separator">
            <Border Background="{TemplateBinding Background}" Height="1"/>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="CheckBox">
      <Setter Property="Background" Value="{DynamicResource InputBg}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource InputBorder}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <Grid x:Name="templateRoot" Background="Transparent" SnapsToDevicePixels="True">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="Auto"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <Border x:Name="checkBoxBorder"
                      BorderBrush="{TemplateBinding BorderBrush}"
                      BorderThickness="{TemplateBinding BorderThickness}"
                      Background="{TemplateBinding Background}"
                      HorizontalAlignment="Center" VerticalAlignment="Center"
                      CornerRadius="4" Width="16" Height="16">
                <Grid x:Name="markGrid">
                  <Path x:Name="optionMark"
                        Data="M1,5 L5,9 L13,1"
                        Stroke="{DynamicResource AccentBrush}"
                        StrokeThickness="2"
                        Margin="2" Opacity="0"
                        Stretch="Uniform"/>
                </Grid>
              </Border>
              <ContentPresenter x:Name="contentPresenter" Grid.Column="1" Margin="6,0,0,0" VerticalAlignment="Center"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="optionMark" Property="Opacity" Value="1"/>
                <Setter TargetName="checkBoxBorder" Property="BorderBrush" Value="{DynamicResource AccentBrush}"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="checkBoxBorder" Property="BorderBrush" Value="{DynamicResource AccentHover}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="AccentBtn" TargetType="Button">
      <Setter Property="Background"      Value="{DynamicResource AccentBrush}"/>
      <Setter Property="Foreground" Value="{DynamicResource HeaderBg}"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Padding"         Value="12,4"/>
      <Setter Property="FontWeight"      Value="SemiBold"/>
      <Setter Property="FontSize"        Value="11"/>
      <Setter Property="Cursor"          Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="{TemplateBinding Background}"
                    CornerRadius="8" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource AccentHover}"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource AccentPress}"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource InputBorder}"/>
                <Setter Property="Foreground" Value="{DynamicResource TextDisabled}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="GhostBtn" TargetType="Button">
      <Setter Property="Background"      Value="Transparent"/>
      <Setter Property="Foreground"      Value="{DynamicResource TextSecondary}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource InputBorder}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding"         Value="8,4"/>
      <Setter Property="FontSize"        Value="10"/>
      <Setter Property="Cursor"          Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="{TemplateBinding Background}"
                    BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}"
                    CornerRadius="7" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource BorderColor}"/>
                <Setter Property="Foreground" Value="{DynamicResource TextPrimary}"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource MenuHover}"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter Property="Foreground" Value="{DynamicResource TextDisabled}"/>
                <Setter TargetName="bd" Property="BorderBrush" Value="{DynamicResource BorderColor}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="NavItem" TargetType="ListBoxItem">
      <Setter Property="Background"    Value="Transparent"/>
      <Setter Property="Foreground"    Value="{DynamicResource TextSecondary}"/>
      <Setter Property="Padding"       Value="8,6"/>
      <Setter Property="Margin"        Value="0,2"/>
      <Setter Property="Cursor"        Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ListBoxItem">
            <Border x:Name="bd" Background="{TemplateBinding Background}"
                    CornerRadius="8" Padding="{TemplateBinding Padding}">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource BorderColor}"/>
                <Setter Property="Foreground" Value="{DynamicResource TextPrimary}"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Background" Value="{DynamicResource RowAlt}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="TextBox">
      <Setter Property="Background"      Value="{DynamicResource InputBg}"/>
      <Setter Property="Foreground"      Value="{DynamicResource TextPrimary}"/>
      <Setter Property="BorderBrush"     Value="{DynamicResource InputBorder}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding"         Value="6,4"/>
      <Setter Property="FontSize"        Value="11"/>
      <Setter Property="CaretBrush"      Value="{DynamicResource AccentBrush}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="border" Background="{TemplateBinding Background}"
                    BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}"
                    CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" Focusable="false" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="true">
                <Setter Property="BorderBrush" TargetName="border" Value="{DynamicResource AccentBrush}"/>
              </Trigger>
              <Trigger Property="IsFocused" Value="true">
                <Setter Property="BorderBrush" TargetName="border" Value="{DynamicResource AccentBrush}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="DarkCombo" TargetType="ComboBox">
      <Setter Property="Background"          Value="{DynamicResource InputBg}"/>
      <Setter Property="Foreground"          Value="{DynamicResource TextPrimary}"/>
      <Setter Property="BorderBrush"         Value="{DynamicResource InputBorder}"/>
      <Setter Property="BorderThickness"     Value="1"/>
      <Setter Property="Padding"             Value="6,4"/>
      <Setter Property="FontSize"            Value="10"/>
      <Setter Property="SnapsToDevicePixels" Value="True"/>
      <Setter Property="MaxDropDownHeight"   Value="200"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBox">
            <Grid>
              <!-- Tüm alana tıklanabilir ToggleButton -->
              <ToggleButton x:Name="ToggleButton"
                            IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"
                            Focusable="False" ClickMode="Press"
                            Background="{TemplateBinding Background}"
                            BorderBrush="{TemplateBinding BorderBrush}"
                            BorderThickness="{TemplateBinding BorderThickness}">
                <ToggleButton.Template>
                  <ControlTemplate TargetType="ToggleButton">
                    <Border x:Name="tb"
                            Background="{TemplateBinding Background}"
                            BorderBrush="{TemplateBinding BorderBrush}"
                            BorderThickness="{TemplateBinding BorderThickness}"
                            CornerRadius="6">
                      <Grid>
                        <Grid.ColumnDefinitions>
                          <ColumnDefinition Width="*"/>
                          <ColumnDefinition Width="20"/>
                        </Grid.ColumnDefinitions>
                        <ContentPresenter Grid.Column="0"/>
                        <Path Grid.Column="1"
                              Data="M0,0 L4,4 L8,0"
                              Stroke="#A1A1AA" StrokeThickness="1.5"
                              HorizontalAlignment="Center" VerticalAlignment="Center"/>
                      </Grid>
                    </Border>
                    <ControlTemplate.Triggers>
                      <Trigger Property="IsMouseOver" Value="True">
                        <Setter TargetName="tb" Property="BorderBrush" Value="{DynamicResource AccentBrush}"/>
                      </Trigger>
                      <Trigger Property="IsChecked" Value="True">
                        <Setter TargetName="tb" Property="BorderBrush" Value="{DynamicResource AccentBrush}"/>
                      </Trigger>
                    </ControlTemplate.Triggers>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>

              <!-- Seçili öğeyi gösteren alan -->
              <ContentPresenter x:Name="ContentSite"
                                Content="{TemplateBinding SelectionBoxItem}"
                                ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"
                                Margin="8,0,24,0"
                                VerticalAlignment="Center"
                                HorizontalAlignment="Left"
                                IsHitTestVisible="False"/>

              <!-- Editable mod için TextBox -->
              <TextBox x:Name="PART_EditableTextBox"
                       Margin="6,0,24,0"
                       Background="Transparent"
                       Foreground="{TemplateBinding Foreground}"
                       BorderThickness="0"
                       CaretBrush="{DynamicResource AccentBrush}"
                       Visibility="Hidden"
                       IsReadOnly="{TemplateBinding IsReadOnly}"
                       VerticalAlignment="Center"/>

              <!-- Dropdown popup -->
              <Popup x:Name="Popup"
                     Placement="Bottom"
                     IsOpen="{TemplateBinding IsDropDownOpen}"
                     AllowsTransparency="True"
                     Focusable="False"
                     PopupAnimation="Slide">
                <Grid SnapsToDevicePixels="True"
                      MinWidth="{TemplateBinding ActualWidth}"
                      MaxHeight="{TemplateBinding MaxDropDownHeight}">
                  <Border Background="{DynamicResource MenuBg}"
                          BorderBrush="{DynamicResource InputBorder}"
                          BorderThickness="1"
                          CornerRadius="6"
                          Margin="0,2,0,0">
                    <ScrollViewer SnapsToDevicePixels="True">
                      <StackPanel IsItemsHost="True"
                                  KeyboardNavigation.DirectionalNavigation="Contained"/>
                    </ScrollViewer>
                  </Border>
                </Grid>
              </Popup>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsEditable" Value="True">
                <Setter TargetName="PART_EditableTextBox" Property="Visibility" Value="Visible"/>
                <Setter TargetName="ContentSite"          Property="Visibility" Value="Hidden"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ComboBoxItem">
      <Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/>
      <Setter Property="Foreground" Value="{DynamicResource TextPrimary}"/>
      <Setter Property="Padding" Value="8,5"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBoxItem">
            <Border x:Name="gd" Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}" CornerRadius="4" Margin="2,1">
              <ContentPresenter />
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="gd" Property="Background" Value="{DynamicResource BorderColor}"/>
              </Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="gd" Property="Background" Value="{DynamicResource AccentBrush}"/>
                <Setter Property="Foreground" Value="{DynamicResource HeaderBg}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key="PkgGrid" TargetType="DataGrid">
      <Setter Property="ClipToBounds" Value="True"/>
      <Setter Property="Background"               Value="Transparent"/>
      <Setter Property="RowBackground"            Value="Transparent"/>
      <Setter Property="AlternatingRowBackground" Value="{DynamicResource RowAlt}"/>
      <Setter Property="Foreground"               Value="{DynamicResource TextPrimary}"/>
      <Setter Property="BorderThickness"          Value="0"/>
      <Setter Property="GridLinesVisibility"      Value="Horizontal"/>
      <Setter Property="HorizontalGridLinesBrush" Value="{DynamicResource BorderColor}"/>
      <Setter Property="HeadersVisibility"        Value="Column"/>
      <Setter Property="CanUserAddRows"           Value="False"/>
      <Setter Property="CanUserDeleteRows"        Value="False"/>
      <Setter Property="AutoGenerateColumns"      Value="False"/>
      <Setter Property="SelectionMode"            Value="Single"/>
      <Setter Property="FontSize"                 Value="10.5"/>
    </Style>

    <Style TargetType="DataGridColumnHeader">
      <Setter Property="Background"      Value="{DynamicResource HeaderBg}"/>
      <Setter Property="Foreground"      Value="{DynamicResource TextSecondary}"/>
      <Setter Property="BorderBrush"     Value="{DynamicResource BorderColor}"/>
      <Setter Property="BorderThickness" Value="0,0,0,1"/>
      <Setter Property="Padding"         Value="8,6"/>
      <Setter Property="FontSize"        Value="9"/>
      <Setter Property="FontWeight"      Value="SemiBold"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="DataGridColumnHeader">
            <Border x:Name="hdrBorder"
                    Background="{TemplateBinding Background}"
                    BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}"
                    Padding="{TemplateBinding Padding}">
              <ContentPresenter VerticalAlignment="Center" HorizontalAlignment="Left"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="DataGridRow">
      <Setter Property="Background" Value="Transparent"/>
      <Style.Triggers>
        <Trigger Property="IsSelected" Value="True">
          <Setter Property="Background" Value="{DynamicResource MenuHover}"/>
        </Trigger>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter Property="Background" Value="{DynamicResource RowAlt}"/>
        </Trigger>
      </Style.Triggers>
    </Style>

    <Style TargetType="DataGridCell">
      <Setter Property="BorderThickness" Value="0"/>
      <Style.Triggers>
        <Trigger Property="IsSelected" Value="True">
          <Setter Property="Background" Value="Transparent"/>
          <Setter Property="Foreground" Value="{DynamicResource TextPrimary}"/>
        </Trigger>
      </Style.Triggers>
    </Style>

    <Style x:Key="ThinProg" TargetType="ProgressBar">
      <Setter Property="Height"          Value="3"/>
      <Setter Property="Background"      Value="{DynamicResource BorderColor}"/>
      <Setter Property="Foreground"      Value="{DynamicResource AccentBrush}"/>
      <Setter Property="BorderThickness" Value="0"/>
    </Style>

    <Style x:Key="DarkTB" TargetType="TextBox">
      <Setter Property="Background"      Value="{DynamicResource InputBg}"/>
      <Setter Property="Foreground"      Value="{DynamicResource TextPrimary}"/>
      <Setter Property="BorderBrush"     Value="{DynamicResource InputBorder}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding"         Value="8,6"/>
      <Setter Property="FontSize"        Value="12"/>
      <Setter Property="CaretBrush"      Value="{DynamicResource AccentBrush}"/>
    </Style>
  </Window.Resources>

  <Border CornerRadius="0" BorderThickness="1" BorderBrush="{DynamicResource BorderColor}"
          Background="{DynamicResource SurfaceBrush}">
    <Grid>
      <Grid.RowDefinitions>
        <RowDefinition Height="36"/>
        <RowDefinition Height="*"/>
      </Grid.RowDefinitions>

      <!-- ==================== Custom Title Bar ==================== -->
      <Grid Grid.Row="0" Background="{DynamicResource HeaderBg}">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>

        <!-- Title + Icon (dragable area, no IsHitTestVisibleInChrome) -->
        <StackPanel Grid.Column="0" Orientation="Horizontal" VerticalAlignment="Center" Margin="12,0,0,0">
          <!-- Microsoft Store icon (gerçek SVG path'leri, viewBox 0 0 960 960 -> 18x18) -->
          <Viewbox Width="18" Height="18" Margin="0,0,8,0">
            <Canvas Width="960" Height="780">
              <Canvas.RenderTransform>
                <TranslateTransform Y="-15"/>
              </Canvas.RenderTransform>
              <!-- Bag body (mavi gradient) -->
              <Path Data="M814.41,124.83H168.55c-45.92,0-45.92,26.66-45.92,26.66v478.48c0,131.84,139.25,140.73,139.25,140.73h429.59c159.98,0,154.06-131.84,154.06-131.84V158.9c0-41.48-31.11-34.07-31.11-34.07Z">
                <Path.Fill>
                  <LinearGradientBrush StartPoint="0.5,0" EndPoint="0.5,1">
                    <GradientStop Offset="0"   Color="#0669BC"/>
                    <GradientStop Offset="0.5" Color="#15528E"/>
                    <GradientStop Offset="1"   Color="#243A5F"/>
                  </LinearGradientBrush>
                </Path.Fill>
              </Path>
              <!-- Çanta kulpları (mavi) -->
              <Path Fill="#1AA9F1" Data="F0 M263.01,157.41c0,17.39,14.1,31.49,31.49,31.49s31.47-14.1,31.47-31.49h-62.96ZM640.76,157.41c0,17.39,14.09,31.49,31.48,31.49s31.48-14.1,31.48-31.49h-62.96ZM325.98,157.41v-78.69h-62.96v78.69h62.96ZM325.98,78.72h314.78V15.75h-314.78v62.96ZM640.76,78.72v78.69h62.96v-78.69h-62.96ZM640.76,78.72h62.96c0-34.77-28.19-62.96-62.96-62.96v62.96ZM325.98,78.72V15.75c-34.77,0-62.96,28.19-62.96,62.96h62.96Z"/>
              <!-- Kulp üst dolgu -->
              <Path Fill="#22BCFF" Data="M325.98,15.76h314.78v62.95h-314.78V15.76Z"/>
              <!-- 4 renkli kare -->
              <Path Fill="#F25022" Data="M467.64,283.32h-141.66v141.66h141.66v-141.66Z"/>
              <Path Fill="#7FBA00" Data="M640.78,283.32h-141.66v141.66h141.66v-141.66Z"/>
              <Path Fill="#FFB900" Data="M640.78,456.44h-141.66v141.66h141.66v-141.66Z"/>
              <Path Fill="#00A4EF" Data="M467.64,456.44h-141.66v141.66h141.66v-141.66Z"/>
            </Canvas>
          </Viewbox>
          <TextBlock x:Name="txtTitleBar" Text="Microsoft Store App Manager 1.7.1"
                     Foreground="{DynamicResource TextPrimary}" FontSize="12" FontWeight="SemiBold"
                     VerticalAlignment="Center"/>
        </StackPanel>

        <!-- Window controls (minimize / maximize / close) -->
        <StackPanel Grid.Column="1" Orientation="Horizontal">
          <Button x:Name="btnMinimize" Style="{StaticResource TitleBarButton}"  Content="&#xE921;" ToolTip="Minimize"/>
          <Button x:Name="btnMaximize" Style="{StaticResource TitleBarButton}"  Content="&#xE922;" ToolTip="Maximize"/>
          <Button x:Name="btnClose"    Style="{StaticResource TitleBarCloseButton}" Content="&#xE8BB;" ToolTip="Close"/>
        </StackPanel>
      </Grid>

      <!-- ==================== Main Content ==================== -->
      <Grid Grid.Row="1">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="160"/>
        <ColumnDefinition Width="*"/>
      </Grid.ColumnDefinitions>

      <Border Grid.Column="0" Background="{DynamicResource SidebarBrush}"
              BorderBrush="{DynamicResource BorderColor}" BorderThickness="0,0,1,0" CornerRadius="12,0,0,12">
        <DockPanel Margin="8,8,8,12">
          <StackPanel DockPanel.Dock="Top" Margin="0,0,0,12">
            <!-- Büyük Microsoft Store kart -->
            <Border Background="{DynamicResource SurfaceBrush}"
                    BorderBrush="{DynamicResource BorderColor}" BorderThickness="1"
                    CornerRadius="10" Padding="10,8,10,10" Margin="4,0,4,0">
              <StackPanel HorizontalAlignment="Center">
                <!-- Büyük Microsoft Store iconu (SVG path'leri, sadece logo bölümü) -->
                <Viewbox Width="80" Height="80" HorizontalAlignment="Center" Margin="0,0,0,6">
                  <Canvas Width="960" Height="780">
                    <Canvas.RenderTransform>
                      <TranslateTransform Y="-15"/>
                    </Canvas.RenderTransform>
                    <Path Data="M814.41,124.83H168.55c-45.92,0-45.92,26.66-45.92,26.66v478.48c0,131.84,139.25,140.73,139.25,140.73h429.59c159.98,0,154.06-131.84,154.06-131.84V158.9c0-41.48-31.11-34.07-31.11-34.07Z">
                      <Path.Fill>
                        <LinearGradientBrush StartPoint="0.5,0" EndPoint="0.5,1">
                          <GradientStop Offset="0"   Color="#0669BC"/>
                          <GradientStop Offset="0.5" Color="#15528E"/>
                          <GradientStop Offset="1"   Color="#243A5F"/>
                        </LinearGradientBrush>
                      </Path.Fill>
                    </Path>
                    <Path Fill="#1AA9F1" Data="F0 M263.01,157.41c0,17.39,14.1,31.49,31.49,31.49s31.47-14.1,31.47-31.49h-62.96ZM640.76,157.41c0,17.39,14.09,31.49,31.48,31.49s31.48-14.1,31.48-31.49h-62.96ZM325.98,157.41v-78.69h-62.96v78.69h62.96ZM325.98,78.72h314.78V15.75h-314.78v62.96ZM640.76,78.72v78.69h62.96v-78.69h-62.96ZM640.76,78.72h62.96c0-34.77-28.19-62.96-62.96-62.96v62.96ZM325.98,78.72V15.75c-34.77,0-62.96,28.19-62.96,62.96h62.96Z"/>
                    <Path Fill="#22BCFF" Data="M325.98,15.76h314.78v62.95h-314.78V15.76Z"/>
                    <Path Fill="#F25022" Data="M467.64,283.32h-141.66v141.66h141.66v-141.66Z"/>
                    <Path Fill="#7FBA00" Data="M640.78,283.32h-141.66v141.66h141.66v-141.66Z"/>
                    <Path Fill="#FFB900" Data="M640.78,456.44h-141.66v141.66h141.66v-141.66Z"/>
                    <Path Fill="#00A4EF" Data="M467.64,456.44h-141.66v141.66h141.66v-141.66Z"/>
                  </Canvas>
                </Viewbox>
                <!-- "Microsoft Store" yazısı (küçük 4 kare + metin) -->
                <StackPanel Orientation="Horizontal" HorizontalAlignment="Center" Margin="0,0,0,4">
                  <Grid Width="14" Height="14" Margin="0,0,5,0">
                    <Grid.RowDefinitions>
                      <RowDefinition Height="*"/>
                      <RowDefinition Height="*"/>
                    </Grid.RowDefinitions>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <Rectangle Grid.Row="0" Grid.Column="0" Fill="#F25022" Margin="0.5"/>
                    <Rectangle Grid.Row="0" Grid.Column="1" Fill="#7FBA00" Margin="0.5"/>
                    <Rectangle Grid.Row="1" Grid.Column="0" Fill="#00A4EF" Margin="0.5"/>
                    <Rectangle Grid.Row="1" Grid.Column="1" Fill="#FFB900" Margin="0.5"/>
                  </Grid>
                  <TextBlock Text="Microsoft Store" Foreground="{DynamicResource TextPrimary}"
                             FontSize="11" FontWeight="SemiBold" VerticalAlignment="Center"/>
                </StackPanel>
              </StackPanel>
            </Border>
          </StackPanel>

          <StackPanel DockPanel.Dock="Bottom" Margin="8,0">
            <Separator Background="{DynamicResource BorderColor}" Margin="0,0,0,12"/>
            <TextBlock x:Name="lblVersion" Text="v1.7.1"
                       Foreground="{DynamicResource TextDisabled}" FontSize="11" Margin="4,0"/>
            <StackPanel Orientation="Horizontal" Margin="4,8,0,0">
              <Ellipse Width="7" Height="7" Fill="#22C55E" VerticalAlignment="Center"/>
              <TextBlock x:Name="lblConnStatus" Text="Connected"
                         Foreground="{DynamicResource TextSecondary}"
                         FontSize="11" Margin="6,0,0,0" VerticalAlignment="Center"/>
            </StackPanel>
          </StackPanel>

          <ListBox x:Name="NavList" Background="Transparent" BorderThickness="0"
                   SelectedIndex="0" ItemContainerStyle="{StaticResource NavItem}">
            <ListBoxItem>
              <StackPanel Orientation="Horizontal">
                <Viewbox Width="12" Height="12" Margin="0,0,8,0" VerticalAlignment="Center">
                  <Path Data="M12,3L2,8V16L12,21L22,16V8L12,3M12,13L4.96,9.5L12,6L19.04,9.5L12,13M18.58,16.5L12,19.74V14.6L19.04,11.12V15.22C19.04,15.75 18.86,16.22 18.58,16.5M5.42,16.5C5.14,16.22 4.96,15.75 4.96,15.22V11.12L12,14.6V19.74L5.42,16.5Z"
                        Fill="{Binding Foreground, RelativeSource={RelativeSource AncestorType=ListBoxItem}}"/>
                </Viewbox>
                <TextBlock x:Name="navFetch" Text="Download Apps" FontSize="11" VerticalAlignment="Center"/>
              </StackPanel>
            </ListBoxItem>
            <ListBoxItem>
              <StackPanel Orientation="Horizontal">
                <Viewbox Width="12" Height="12" Margin="0,0,8,0" VerticalAlignment="Center">
                  <Path Data="M9.5,3A6.5,6.5 0 0,1 16,9.5C16,11.11 15.41,12.59 14.44,13.73L14.71,14H15.5L20.5,19L19,20.5L14,15.5V14.71L13.73,14.44C12.59,15.41 11.11,16 9.5,16A6.5,6.5 0 0,1 3,9.5A6.5,6.5 0 0,1 9.5,3M9.5,5C7,5 5,7 5,9.5C5,12 7,14 9.5,14C12,14 14,12 14,9.5C14,7 12,5 9.5,5Z"
                        Fill="{Binding Foreground, RelativeSource={RelativeSource AncestorType=ListBoxItem}}"/>
                </Viewbox>
                <TextBlock x:Name="navInstalled" Text="Installed Apps" FontSize="11" VerticalAlignment="Center"/>
              </StackPanel>
            </ListBoxItem>
            <ListBoxItem>
              <StackPanel Orientation="Horizontal">
                <Viewbox Width="12" Height="12" Margin="0,0,8,0" VerticalAlignment="Center">
                  <Path Data="M5,20H19V18H5M19,9H15V3H9V9H5L12,16L19,9Z"
                        Fill="{Binding Foreground, RelativeSource={RelativeSource AncestorType=ListBoxItem}}"/>
                </Viewbox>
                <TextBlock x:Name="navDownloads" Text="Downloads" FontSize="11" VerticalAlignment="Center"/>
              </StackPanel>
            </ListBoxItem>
            <ListBoxItem>
              <StackPanel Orientation="Horizontal">
                <Viewbox Width="12" Height="12" Margin="0,0,8,0" VerticalAlignment="Center">
                  <Path Data="M12,15.5A3.5,3.5 0 0,1 8.5,12A3.5,3.5 0 0,1 12,8.5A3.5,3.5 0 0,1 15.5,12A3.5,3.5 0 0,1 12,15.5M19.43,12.97C19.47,12.65 19.5,12.33 19.5,12C19.5,11.67 19.47,11.35 19.43,11.03L21.54,9.37C21.73,9.22 21.78,8.97 21.65,8.76L19.65,5.3C19.5,5.1 19.27,5.03 19.07,5.11L16.59,6.11C16.08,5.71 15.5,5.39 14.88,5.13L14.5,2.42C14.46,2.2 14.27,2.05 14.05,2.05H10.05C9.83,2.05 9.64,2.2 9.6,2.42L9.22,5.13C8.6,5.39 8.02,5.71 7.5,6.11L5.03,5.11C4.83,5.03 4.6,5.1 4.47,5.3L2.47,8.76C2.35,8.97 2.4,9.22 2.59,9.37L4.7,11.03C4.66,11.35 4.63,11.67 4.63,12C4.63,12.33 4.66,12.65 4.7,12.97L2.59,14.63C2.4,14.78 2.35,15.03 2.47,15.24L4.47,18.7C4.6,18.9 4.83,18.97 5.03,18.89L7.5,17.89C8.02,18.29 8.6,18.61 9.22,18.87L9.6,21.58C9.64,21.8 9.83,21.95 10.05,21.95H14.05C14.27,21.95 14.46,21.8 14.5,21.58L14.88,18.87C15.5,18.61 16.08,18.29 16.59,17.89L19.07,18.89C19.27,18.97 19.5,18.9 19.65,18.7L21.65,15.24C21.78,15.03 21.73,14.78 21.54,14.63L19.43,12.97Z"
                        Fill="{Binding Foreground, RelativeSource={RelativeSource AncestorType=ListBoxItem}}"/>
                </Viewbox>
                <TextBlock x:Name="navSettings" Text="Settings" FontSize="11" VerticalAlignment="Center"/>
              </StackPanel>
            </ListBoxItem>
            <ListBoxItem>
              <StackPanel Orientation="Horizontal">
                <Viewbox Width="12" Height="12" Margin="0,0,8,0" VerticalAlignment="Center">
                  <Path Data="M12,20A8,8 0 0,0 20,12A8,8 0 0,0 12,4A8,8 0 0,0 4,12A8,8 0 0,0 12,20M12,2A10,10 0 0,1 22,12A10,10 0 0,1 12,22C6.47,22 2,17.53 2,12A10,10 0 0,1 12,2M12.5,7V12.25L17,14.92L16.25,16.15L11,13V7H12.5Z"
                        Fill="{Binding Foreground, RelativeSource={RelativeSource AncestorType=ListBoxItem}}"/>
                </Viewbox>
                <TextBlock x:Name="navHistory" Text="History" FontSize="11" VerticalAlignment="Center"/>
              </StackPanel>
            </ListBoxItem>
          </ListBox>
        </DockPanel>
      </Border>

      <Grid Grid.Column="1" Margin="16,14,16,12">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <Grid Grid.Row="0" Margin="0,0,0,15">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <!-- Sadece Yüklü Uygulamalar / Geçmiş gibi alt-sayfa olduğunda
               görünen kompakt başlık. Fetch sekmesinde gizlenebilir ya da
               tutarlılık için her sayfada kalır. -->
          <StackPanel x:Name="pageHeader" Grid.Column="0" VerticalAlignment="Center">
            <TextBlock x:Name="lblPageTitle" Text="Fetch Store Packages"
                       Foreground="{DynamicResource TextPrimary}"
                       FontSize="18" FontWeight="SemiBold"/>
            <TextBlock x:Name="lblPageSub"
                       Text="Paste a Microsoft Store URL, Product ID or Package Family Name"
                       Foreground="{DynamicResource TextSecondary}"
                       FontSize="11" Margin="0,2,0,0"/>
          </StackPanel>
          <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
            <Button x:Name="btnTheme" Content="&#xE793;" Width="36" Height="36"
                    Style="{StaticResource GhostBtn}" Margin="0,0,8,0"
                    FontFamily="Segoe MDL2 Assets" FontSize="14"
                    ToolTip="Theme"/>
            <Button x:Name="btnLang"  Content="TR" Width="44" Height="36"
                    Style="{StaticResource GhostBtn}" FontWeight="Bold" FontSize="11"
                    ToolTip="Language"/>
          </StackPanel>
        </Grid>

        <!-- Input card - tutarlı yükseklik, her alana başlık etiketi -->
        <Border x:Name="inputCard" Grid.Row="1" Background="{DynamicResource CardBrush}"
                BorderBrush="{DynamicResource BorderColor}" BorderThickness="1" CornerRadius="10"
                Padding="14" Margin="0,0,0,12">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="120"/>
              <ColumnDefinition Width="110"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="32"/>
              <RowDefinition Height="10"/>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="32"/>
            </Grid.RowDefinitions>

            <!-- Üst sıra başlıkları -->
            <TextBlock x:Name="lblFieldPackage" Grid.Row="0" Grid.Column="0" Text="Package Name / Product ID"
                       Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"
                       Margin="2,0,8,4"/>
            <TextBlock x:Name="lblFieldArch" Grid.Row="0" Grid.Column="1" Text="Architecture"
                       Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"
                       Margin="0,0,8,4"/>
            <TextBlock x:Name="lblFieldRing" Grid.Row="0" Grid.Column="2" Text="Release Ring"
                       Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"
                       Margin="0,0,8,4"/>

            <!-- Üst sıra inputlar -->
            <ComboBox x:Name="cmbPackage" Grid.Row="1" Grid.Column="0" Margin="0,0,8,0"
                      Style="{StaticResource DarkCombo}"
                      IsEditable="True" IsTextSearchEnabled="False"
                      FontSize="11.5" VerticalContentAlignment="Center"
                      ToolTip="Search or select a package name..."/>
            <ComboBox x:Name="cmbArch" Grid.Row="1" Grid.Column="1" Margin="0,0,8,0"
                      Style="{StaticResource DarkCombo}" VerticalContentAlignment="Center">
              <ComboBoxItem Content="x64" IsSelected="True"/>
              <ComboBoxItem Content="x86"/>
              <ComboBoxItem Content="ARM64"/>
              <ComboBoxItem Content="ARM"/>
            </ComboBox>
            <ComboBox x:Name="cmbRing" Grid.Row="1" Grid.Column="2" Margin="0,0,8,0"
                      Style="{StaticResource DarkCombo}" VerticalContentAlignment="Center">
              <ComboBoxItem Content="Retail" IsSelected="True"/>
              <ComboBoxItem Content="Preview"/>
              <ComboBoxItem Content="Fast"/>
              <ComboBoxItem Content="Slow"/>
            </ComboBox>

            <!-- Alt sıra başlığı (URL alanı) -->
            <TextBlock x:Name="lblUrl" Grid.Row="3" Grid.Column="0" Grid.ColumnSpan="3"
                       Text="Microsoft Store URL or Product ID (optional)"
                       Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"
                       Margin="2,0,8,4"/>

            <!-- Alt sıra URL TextBox -->
            <TextBox x:Name="txtUrl" Grid.Row="4" Grid.Column="0" Grid.ColumnSpan="3" Margin="0,0,8,0"
                     Style="{StaticResource DarkTB}" VerticalContentAlignment="Center"
                     ToolTip="Paste a full Microsoft Store URL or just the Product ID"/>

            <!-- Sağda tüm yüksekliğe yayılı Fetch butonu -->
            <Button x:Name="btnFetch" Grid.Row="0" Grid.RowSpan="5" Grid.Column="3"
                    Content="Fetch"
                    Style="{StaticResource AccentBtn}" VerticalAlignment="Stretch"
                    MinWidth="100" Padding="20,0" FontSize="13" FontWeight="SemiBold"
                    Margin="0,12,0,0"/>
          </Grid>
        </Border>

        <!-- Fetch Packages toolbar (sadece index 0) -->
        <WrapPanel x:Name="fetchToolbar" Grid.Row="2" Orientation="Horizontal" Margin="0,0,0,12">
          <Button x:Name="btnSelectAll"   Content="Select All"       Style="{StaticResource GhostBtn}" Margin="0,0,4,0"/>
          <Button x:Name="btnDeselectAll" Content="Deselect All"     Style="{StaticResource GhostBtn}" Margin="0,0,4,0"/>
          <Button x:Name="btnDownloadAll" Content="Download All"     Style="{StaticResource GhostBtn}" Margin="0,0,4,0" Foreground="{DynamicResource AccentBrush}"/>
          <Button x:Name="btnBrowse"      Content="Browse Packages"  Style="{StaticResource GhostBtn}" Margin="0,0,4,0"/>
          <Button x:Name="btnClear"       Content="Clear List"       Style="{StaticResource GhostBtn}" Margin="0,0,4,0"/>
          <Button x:Name="btnReset"       Content="Reset"            Style="{StaticResource GhostBtn}"/>
        </WrapPanel>

        <!-- Installed Apps toolbar (sadece index 1) -->
        <Grid x:Name="installedToolbar" Grid.Row="2" Margin="0,0,0,8" Visibility="Collapsed">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="6"/>
            <RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>

          <!-- ── Satır 1: Sayaç (sol) | Kanal + Yenile + Status (orta) | Uninstall + Update (sağ) ── -->
          <Grid Grid.Row="0">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="Auto" MinWidth="80"/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>

            <!-- Uygulama sayacı -->
            <TextBlock x:Name="lblInstalledCount" Grid.Column="0"
                       Text="Scanning..." Foreground="{DynamicResource TextPrimary}"
                       FontSize="11" FontWeight="SemiBold" VerticalAlignment="Center"
                       Margin="0,0,12,0" TextTrimming="CharacterEllipsis"/>

            <!-- Kanal etiketi + combo -->
            <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,6,0">
              <TextBlock x:Name="lblRingLabel" Text="Kanal:" Foreground="{DynamicResource TextSecondary}"
                         FontSize="10" VerticalAlignment="Center" Margin="0,0,5,0"/>
              <ComboBox x:Name="cmbInstalledRing" Style="{StaticResource DarkCombo}" Width="88">
                <ComboBoxItem Content="Retail" IsSelected="True"/>
                <ComboBoxItem Content="Preview"/>
                <ComboBoxItem Content="Fast"/>
                <ComboBoxItem Content="Slow"/>
              </ComboBox>
            </StackPanel>

            <!-- Yeniden Tara butonu -->
            <Button x:Name="btnRescan" Grid.Column="2" Content="Yeniden Tara"
                    Style="{StaticResource GhostBtn}" Margin="0,0,8,0"/>

            <!-- Fetch durum metni - elastik boşluk doldurur -->
            <TextBlock x:Name="lblInstFetchStatus" Grid.Column="3"
                       Text="" Foreground="{DynamicResource TextSecondary}"
                       FontSize="10" VerticalAlignment="Center"
                       TextTrimming="CharacterEllipsis" Margin="0,0,8,0"/>

            <!-- Seçileni Kaldır -->
            <Button x:Name="btnUninstallSelected" Grid.Column="4" Content="Seçileni Kaldır"
                    Style="{StaticResource GhostBtn}" Margin="0,0,6,0" IsEnabled="False"/>

            <!-- Seçileni Güncelle -->
            <Button x:Name="btnUpdateSelected" Grid.Column="5" Content="Seçileni Güncelle"
                    Style="{StaticResource AccentBtn}" IsEnabled="False"/>
          </Grid>

          <!-- ── Satır 2 (boşluk) ── -->

          <!-- ── Satır 3: Arama | Tümünü Seç | Sistem uyg. | Kurulum modu ── -->
          <Grid Grid.Row="2">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="150" MinWidth="80"/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>

            <!-- Arama kutusu -->
            <TextBox x:Name="txtInstalledSearch" Grid.Column="0"
                     Margin="0,0,8,0" FontSize="10" ToolTip="Ara..."/>

            <!-- Tümünü Seç checkbox -->
            <CheckBox x:Name="chkInstalledAll" Grid.Column="1"
                      Content="Tümünü Seç" Foreground="{DynamicResource TextSecondary}"
                      FontSize="10" VerticalAlignment="Center" Margin="0,0,14,0"/>

            <!-- Sistem uygulamalarını göster -->
            <CheckBox x:Name="chkShowSystemApps" Grid.Column="2"
                      Content="Sistem uygulamalarını göster" Foreground="{DynamicResource TextSecondary}"
                      FontSize="10" VerticalAlignment="Center"
                      ToolTip="Varsayılan olarak gizli - Windows bileşenleri, çalışma zamanları, dil paketleri"/>

            <!-- Esnek boşluk -->
            <Grid Grid.Column="3"/>

            <!-- Kurulum modu: Tüm Kullanıcılar / Mevcut Kullanıcı -->
            <StackPanel Grid.Column="4" Orientation="Horizontal" VerticalAlignment="Center">
              <TextBlock x:Name="lblInstallLabel" Text="Kurulum:" Foreground="{DynamicResource TextSecondary}"
                         FontSize="10" VerticalAlignment="Center" Margin="0,0,8,0"/>
              <RadioButton x:Name="radAllUsers" Content="Tüm Kullanıcılar"
                           Foreground="{DynamicResource TextPrimary}" FontSize="10"
                           IsChecked="True" Margin="0,0,10,0" VerticalAlignment="Center"/>
              <RadioButton x:Name="radCurrentUser" Content="Mevcut Kullanıcı"
                           Foreground="{DynamicResource TextPrimary}" FontSize="10"
                           VerticalAlignment="Center"/>
            </StackPanel>
          </Grid>
        </Grid>

        <Border Grid.Row="3" Background="{DynamicResource ListBrush}"
                BorderBrush="{DynamicResource BorderColor}" BorderThickness="1" CornerRadius="0,0,10,10">
          <!-- Sekme içerikleri -->
          <Grid>
            <!-- Fetch Packages (index 0) -->
            <DataGrid x:Name="lvPackages" Style="{StaticResource PkgGrid}" Visibility="Visible">
              <DataGrid.ContextMenu>
                <ContextMenu Background="{DynamicResource MenuBg}" BorderBrush="{DynamicResource InputBorder}" BorderThickness="1">
                  <MenuItem x:Name="ctxCopyName"    Header="Copy File Name"          Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxCopyVersion" Header="Copy Version"            Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxCopyUrl"     Header="Copy Download URL"       Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxCopyStoreId" Header="Copy Store ID"           Foreground="{DynamicResource TextPrimary}"/>
                  <Separator Background="{DynamicResource InputBorder}"/>
                  <MenuItem x:Name="ctxSelectVer"   Header="Select Version..."       Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxFileInfo"    Header="File Information..."     Foreground="{DynamicResource TextPrimary}"/>
                  <Separator Background="{DynamicResource InputBorder}"/>
                  <MenuItem x:Name="ctxOpenUrl"     Header="Open URL in Browser"     Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxOpenStore"   Header="Open in Microsoft Store" Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxOpenFolder"  Header="Open Download Folder"    Foreground="{DynamicResource TextPrimary}"/>
                  <Separator Background="{DynamicResource InputBorder}"/>
                  <MenuItem x:Name="ctxToggle"      Header="Select / Deselect"       Foreground="{DynamicResource TextPrimary}"/>
                </ContextMenu>
              </DataGrid.ContextMenu>
              <DataGrid.Columns>
                <DataGridTemplateColumn Width="44" MinWidth="44" CanUserResize="False" CanUserSort="False">
                  <DataGridTemplateColumn.Header>
                    <CheckBox x:Name="chkAll" IsThreeState="True" Foreground="{DynamicResource TextSecondary}"/>
                  </DataGridTemplateColumn.Header>
                  <DataGridTemplateColumn.CellTemplate>
                    <DataTemplate>
                      <CheckBox IsChecked="{Binding IsChecked, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"
                                HorizontalAlignment="Center" VerticalAlignment="Center" Margin="4,0"/>
                    </DataTemplate>
                  </DataGridTemplateColumn.CellTemplate>
                </DataGridTemplateColumn>
                <DataGridTextColumn Header="Package" Binding="{Binding FileName}" Width="*" MinWidth="120" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock">
                      <Setter Property="Padding"           Value="12,10"/>
                      <Setter Property="TextTrimming"      Value="CharacterEllipsis"/>
                      <Setter Property="VerticalAlignment" Value="Center"/>
                      <Setter Property="Foreground"        Value="{Binding RowFg}"/>
                    </Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <DataGridTextColumn Header="Version" Binding="{Binding Version}" Width="120" MinWidth="90" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock">
                      <Setter Property="Padding"           Value="12,10"/>
                      <Setter Property="VerticalAlignment" Value="Center"/>
                      <Setter Property="Foreground" Value="{DynamicResource TextSecondary}"/>
                    </Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <DataGridTextColumn Header="Size" Binding="{Binding SizeText}" Width="90" MinWidth="70" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock">
                      <Setter Property="Padding"           Value="12,10"/>
                      <Setter Property="VerticalAlignment" Value="Center"/>
                      <Setter Property="Foreground" Value="{DynamicResource TextSecondary}"/>
                    </Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <DataGridTemplateColumn Header="Status" Width="110" MinWidth="90" IsReadOnly="True">
                  <DataGridTemplateColumn.CellTemplate>
                    <DataTemplate>
                      <Border CornerRadius="5" Padding="8,3" Margin="8,6"
                              Background="{Binding StatusBg}" HorizontalAlignment="Left">
                        <TextBlock Text="{Binding Status}" Foreground="{Binding StatusFg}"
                                   FontSize="10" FontWeight="SemiBold" VerticalAlignment="Center"/>
                      </Border>
                    </DataTemplate>
                  </DataGridTemplateColumn.CellTemplate>
                </DataGridTemplateColumn>
              </DataGrid.Columns>
            </DataGrid>

            <!-- Installed Apps (index 1) -->
            <DataGrid x:Name="lvInstalled" Style="{StaticResource PkgGrid}" Visibility="Collapsed">
              <DataGrid.ContextMenu>
                <ContextMenu Background="{DynamicResource MenuBg}" BorderBrush="{DynamicResource InputBorder}" BorderThickness="1">
                  <MenuItem x:Name="ctxInstUninstall" Header="Uninstall Application" Foreground="#FCA5A5" FontWeight="Bold"/>
                  <Separator/>
                  <MenuItem x:Name="ctxInstCopyPfn"   Header="Copy PackageFamilyName" Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxInstCopyName"  Header="Copy Name"              Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxInstCopyVer"   Header="Copy Installed Version" Foreground="{DynamicResource TextPrimary}"/>
                  <Separator/>
                  <MenuItem x:Name="ctxInstOpenStore"  Header="Open in Microsoft Store"  Foreground="{DynamicResource TextPrimary}"/>
                  <MenuItem x:Name="ctxInstOpenFolder" Header="Open Install Folder"       Foreground="{DynamicResource TextPrimary}"/>
                </ContextMenu>
              </DataGrid.ContextMenu>
              <DataGrid.Columns>
                <!-- Checkbox -->
                <DataGridTemplateColumn Width="44" MinWidth="44" CanUserResize="False" CanUserSort="False">
                  <DataGridTemplateColumn.CellTemplate>
                    <DataTemplate>
                      <CheckBox IsChecked="{Binding IsChecked, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"
                                HorizontalAlignment="Center" VerticalAlignment="Center"/>
                    </DataTemplate>
                  </DataGridTemplateColumn.CellTemplate>
                </DataGridTemplateColumn>
                <!-- Application - esnek genişlik, en az 120 -->
                <DataGridTextColumn Header="Application" Binding="{Binding FileName}" Width="*" MinWidth="120" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock">
                      <Setter Property="Padding" Value="12,10"/>
                      <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
                      <Setter Property="VerticalAlignment" Value="Center"/>
                      <Setter Property="Foreground" Value="{Binding RowFg}"/>
                    </Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <!-- Installed Version - sabit, en az 100 -->
                <DataGridTextColumn Header="Installed" Binding="{Binding Version}" Width="120" MinWidth="100" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock">
                      <Setter Property="Padding" Value="12,10"/>
                      <Setter Property="VerticalAlignment" Value="Center"/>
                      <Setter Property="Foreground" Value="{DynamicResource TextSecondary}"/>
                    </Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <!-- Store Version - sabit, en az 100 -->
                <DataGridTextColumn Header="Store" Binding="{Binding SizeText}" Width="120" MinWidth="100" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock">
                      <Setter Property="Padding" Value="12,10"/>
                      <Setter Property="VerticalAlignment" Value="Center"/>
                      <Setter Property="Foreground" Value="{DynamicResource AccentBrush}"/>
                    </Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <!-- Status - sabit 110, içeriği HorizontalAlignment="Stretch" ile tam doldur -->
                <DataGridTemplateColumn Header="Status" Width="110" MinWidth="90" IsReadOnly="True">
                  <DataGridTemplateColumn.CellTemplate>
                    <DataTemplate>
                      <Border CornerRadius="5" Padding="8,3" Margin="8,6"
                              Background="{Binding StatusBg}" HorizontalAlignment="Left">
                        <TextBlock Text="{Binding Status}" Foreground="{Binding StatusFg}"
                                   FontSize="10" FontWeight="SemiBold" VerticalAlignment="Center"/>
                      </Border>
                    </DataTemplate>
                  </DataGridTemplateColumn.CellTemplate>
                </DataGridTemplateColumn>
              </DataGrid.Columns>
            </DataGrid>

            <!-- Downloads (index 2) -->
            <ScrollViewer x:Name="pnlDownloads" Visibility="Collapsed"
                          VerticalScrollBarVisibility="Auto" Background="Transparent">
              <StackPanel Margin="16">
                <Border Background="{DynamicResource CardBrush}" BorderBrush="{DynamicResource BorderColor}" BorderThickness="1"
                        CornerRadius="10" Padding="16" Margin="0,0,0,12">
                  <Grid>
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="Auto"/>
                      <ColumnDefinition Width="Auto"/>
                      <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0">
                      <TextBlock x:Name="lblDlOverall" Text="OVERALL PROGRESS" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold" Margin="0,0,0,4"/>
                      <TextBlock x:Name="lblDlPercent" Text="0%" Foreground="{DynamicResource TextPrimary}" FontSize="28" FontWeight="Bold"/>
                      <ProgressBar x:Name="progDownload" Height="4" Margin="0,8,0,0"
                                   Background="{DynamicResource BorderColor}" Foreground="#F59E0B" BorderThickness="0"
                                   Value="0" Maximum="100"/>
                    </StackPanel>
                    <StackPanel Grid.Column="1" Margin="24,0" VerticalAlignment="Center">
                      <TextBlock x:Name="lblDlSpeedHdr" Text="SPEED" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"/>
                      <TextBlock x:Name="lblDlSpeed" Text="0 MB/s" Foreground="{DynamicResource TextPrimary}" FontSize="13" FontWeight="SemiBold"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2" Margin="0,0,24,0" VerticalAlignment="Center">
                      <TextBlock x:Name="lblDlEtaHdr" Text="ETA" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"/>
                      <TextBlock x:Name="lblDlEta" Text="--:--:--" Foreground="{DynamicResource TextPrimary}" FontSize="13" FontWeight="SemiBold"/>
                    </StackPanel>
                    <StackPanel Grid.Column="3" VerticalAlignment="Center">
                      <TextBlock x:Name="lblDlQueuedHdr" Text="QUEUED" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"/>
                      <TextBlock x:Name="lblDlQueued" Text="0 / 0" Foreground="{DynamicResource TextPrimary}" FontSize="13" FontWeight="SemiBold"/>
                    </StackPanel>
                  </Grid>
                </Border>
                <ItemsControl x:Name="dlCards">
                  <ItemsControl.ItemTemplate>
                    <DataTemplate>
                      <Border Background="{DynamicResource CardBrush}" BorderBrush="{DynamicResource BorderColor}" BorderThickness="1"
                              CornerRadius="8" Padding="12" Margin="0,0,0,8">
                        <Grid>
                          <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="Auto"/>
                          </Grid.ColumnDefinitions>
                          <StackPanel>
                            <TextBlock Text="{Binding FileName}" Foreground="{DynamicResource TextPrimary}" FontSize="11" FontWeight="SemiBold"/>
                            <TextBlock Text="{Binding Status}" Foreground="{DynamicResource TextSecondary}" FontSize="10" Margin="0,2,0,4"/>
                            <ProgressBar Height="3" Background="{DynamicResource BorderColor}" Foreground="{Binding StatusBg}"
                                         BorderThickness="0" Value="{Binding SizeBytes}" Maximum="100"/>
                          </StackPanel>
                        </Grid>
                      </Border>
                    </DataTemplate>
                  </ItemsControl.ItemTemplate>
                </ItemsControl>
                <!-- Log -->
                <Border Background="{DynamicResource ListBrush}" BorderBrush="{DynamicResource BorderColor}" BorderThickness="1"
                        CornerRadius="8" Padding="12" Margin="0,8,0,0">
                  <StackPanel>
                    <TextBlock x:Name="lblInstallerLog" Text="INSTALLER LOG" Foreground="{DynamicResource TextSecondary}" FontSize="9"
                               FontWeight="SemiBold" Margin="0,0,0,8"/>
                    <TextBox x:Name="txtLog" Background="Transparent" Foreground="{DynamicResource TextSecondary}"
                             BorderThickness="0" FontFamily="Consolas" FontSize="10"
                             IsReadOnly="True" TextWrapping="Wrap" MaxHeight="180"
                             Text=""/>
                  </StackPanel>
                </Border>
              </StackPanel>
            </ScrollViewer>

            <!-- Settings (index 3) -->
            <ScrollViewer x:Name="pnlSettings" Visibility="Collapsed"
                          VerticalScrollBarVisibility="Auto" Background="Transparent">
              <StackPanel Margin="16">
                <!-- General -->
                <TextBlock x:Name="lblSetGeneral" Text="GENERAL" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <Border Background="{DynamicResource CardBrush}" BorderBrush="{DynamicResource BorderColor}" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,0,0,16">
                  <StackPanel>
                    <Grid Margin="0,0,0,14">
                      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                      <StackPanel>
                        <TextBlock x:Name="lblSetLang" Text="Language" Foreground="{DynamicResource TextPrimary}" FontSize="12" FontWeight="SemiBold"/>
                        <TextBlock x:Name="lblSetLangSub" Text="UI display language" Foreground="{DynamicResource TextSecondary}" FontSize="10"/>
                      </StackPanel>
                      <ComboBox x:Name="cmbSettingsLang" Grid.Column="1" Style="{StaticResource DarkCombo}" Width="100">
                        <ComboBoxItem Content="English" IsSelected="True"/>
                        <ComboBoxItem Content="Türkçe"/>
                      </ComboBox>
                    </Grid>
                    <Separator Background="{DynamicResource BorderColor}" Margin="0,0,0,14"/>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                      <StackPanel>
                        <TextBlock x:Name="lblSetTheme" Text="Theme" Foreground="{DynamicResource TextPrimary}" FontSize="12" FontWeight="SemiBold"/>
                        <TextBlock x:Name="lblSetThemeSub" Text="Dark / Light appearance" Foreground="{DynamicResource TextSecondary}" FontSize="10"/>
                      </StackPanel>
                      <ComboBox x:Name="cmbSettingsTheme" Grid.Column="1" Style="{StaticResource DarkCombo}" Width="100">
                        <ComboBoxItem Content="Dark" IsSelected="True"/>
                        <ComboBoxItem Content="Light"/>
                      </ComboBox>
                    </Grid>
                  </StackPanel>
                </Border>
                <!-- Downloads -->
                <TextBlock x:Name="lblSetDownloads" Text="DOWNLOADS" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <Border Background="{DynamicResource CardBrush}" BorderBrush="{DynamicResource BorderColor}" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,0,0,16">
                  <StackPanel>
                    <Grid Margin="0,0,0,14">
                      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                      <StackPanel>
                        <TextBlock x:Name="lblSetDlFolder" Text="Default Download Folder" Foreground="{DynamicResource TextPrimary}" FontSize="12" FontWeight="SemiBold"/>
                        <TextBlock x:Name="lblDlFolder" Text="" Foreground="{DynamicResource TextSecondary}" FontSize="10"/>
                      </StackPanel>
                      <Button x:Name="btnChangeDlFolder" Grid.Column="1" Content=""
                              Style="{StaticResource GhostBtn}" Width="70"/>
                    </Grid>
                    <Separator Background="{DynamicResource BorderColor}" Margin="0,0,0,14"/>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                      <StackPanel>
                        <TextBlock x:Name="lblSetArch" Text="Architecture" Foreground="{DynamicResource TextPrimary}" FontSize="12" FontWeight="SemiBold"/>
                        <TextBlock x:Name="lblSetArchSub" Text="Default package architecture" Foreground="{DynamicResource TextSecondary}" FontSize="10"/>
                      </StackPanel>
                      <ComboBox x:Name="cmbSettingsArch" Grid.Column="1" Style="{StaticResource DarkCombo}" Width="100">
                        <ComboBoxItem Content="x64" IsSelected="True"/>
                        <ComboBoxItem Content="x86"/>
                        <ComboBoxItem Content="ARM64"/>
                        <ComboBoxItem Content="ARM"/>
                      </ComboBox>
                    </Grid>
                    <Separator Background="{DynamicResource BorderColor}" Margin="0,14,0,14"/>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                      <StackPanel>
                        <TextBlock x:Name="lblSetRing" Text="Default Ring" Foreground="{DynamicResource TextPrimary}" FontSize="12" FontWeight="SemiBold"/>
                        <TextBlock x:Name="lblSetRingSub" Text="Store release ring" Foreground="{DynamicResource TextSecondary}" FontSize="10"/>
                      </StackPanel>
                      <ComboBox x:Name="cmbSettingsRing" Grid.Column="1" Style="{StaticResource DarkCombo}" Width="100">
                        <ComboBoxItem Content="Retail" IsSelected="True"/>
                        <ComboBoxItem Content="Preview"/>
                        <ComboBoxItem Content="Fast"/>
                        <ComboBoxItem Content="Slow"/>
                      </ComboBox>
                    </Grid>
                  </StackPanel>
                </Border>
                <!-- Apply Settings Button -->
                <Button x:Name="btnApplySettings"
                        Content=""
                        Style="{StaticResource AccentBtn}"
                        HorizontalAlignment="Stretch"
                        Padding="0,12"
                        FontSize="13"
                        Margin="0,0,0,16"/>
                <!-- About -->
                <TextBlock x:Name="lblSetAbout" Text="ABOUT" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold" Margin="0,0,0,10"/>
                <Border Background="{DynamicResource CardBrush}" BorderBrush="{DynamicResource BorderColor}" BorderThickness="1" CornerRadius="10" Padding="16">
                  <StackPanel>
                    <TextBlock Text="Microsoft Store App Manager" Foreground="{DynamicResource TextPrimary}" FontSize="14" FontWeight="Bold"/>
                    <TextBlock Text="v1.7.1  ·  WPF Edition" Foreground="{DynamicResource TextSecondary}" FontSize="11" Margin="0,4,0,8"/>
                    <TextBlock x:Name="lblSetRuntimeHdr" Text="RUNTIME" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"/>
                    <TextBlock x:Name="lblRuntime" Text="PowerShell 5.1" Foreground="{DynamicResource TextPrimary}" FontSize="11" Margin="0,2,0,8"/>
                    <TextBlock x:Name="lblSetTargetOS" Text="TARGET OS" Foreground="{DynamicResource TextSecondary}" FontSize="9" FontWeight="SemiBold"/>
                    <TextBlock Text="Windows 10 / 11" Foreground="{DynamicResource TextPrimary}" FontSize="11" Margin="0,2,0,0"/>
                  </StackPanel>
                </Border>
              </StackPanel>
            </ScrollViewer>

            <!-- History (index 4) -->
            <DataGrid x:Name="lvHistory" Style="{StaticResource PkgGrid}" Visibility="Collapsed">
              <DataGrid.Columns>
                <DataGridTextColumn Header="Time"    Binding="{Binding Version}"  Width="75" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock"><Setter Property="Padding" Value="12,10"/><Setter Property="Foreground" Value="{DynamicResource TextSecondary}"/></Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <DataGridTextColumn Header="Package" Binding="{Binding FileName}" Width="2*" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock"><Setter Property="Padding" Value="12,10"/><Setter Property="Foreground" Value="{Binding RowFg}"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <DataGridTextColumn Header="Size"    Binding="{Binding SizeText}" Width="90" IsReadOnly="True">
                  <DataGridTextColumn.ElementStyle>
                    <Style TargetType="TextBlock"><Setter Property="Padding" Value="12,10"/><Setter Property="Foreground" Value="{DynamicResource TextSecondary}"/><Setter Property="HorizontalAlignment" Value="Right"/></Style>
                  </DataGridTextColumn.ElementStyle>
                </DataGridTextColumn>
                <DataGridTemplateColumn Header="Result" Width="120" IsReadOnly="True">
                  <DataGridTemplateColumn.CellTemplate>
                    <DataTemplate>
                      <Border CornerRadius="5" Padding="8,3" Margin="8,6"
                              Background="{Binding StatusBg}" HorizontalAlignment="Left">
                        <TextBlock Text="{Binding Status}" Foreground="{Binding StatusFg}"
                                   FontSize="11" FontWeight="Medium"/>
                      </Border>
                    </DataTemplate>
                  </DataGridTemplateColumn.CellTemplate>
                </DataGridTemplateColumn>
              </DataGrid.Columns>
            </DataGrid>

          </Grid>
        </Border>

        <StackPanel Grid.Row="4" Margin="0,10,0,0">
          <ProgressBar x:Name="progMain" Style="{StaticResource ThinProg}" Value="0" Maximum="100"/>
          <TextBlock x:Name="lblStatus" Text="Ready" FontSize="11" Margin="0,5,0,0"
                     Foreground="{DynamicResource TextSecondary}"/>
        </StackPanel>

        <Grid Grid.Row="5" Margin="0,12,0,0">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="*"/>
          </Grid.ColumnDefinitions>
          <Button x:Name="btnDownload"   Grid.Column="0" Content="Download Selected"
                  Style="{StaticResource AccentBtn}" Margin="0,0,8,0" IsEnabled="False"/>
          <Button x:Name="btnInstall"    Grid.Column="1" Content="Install Apps"
                  Style="{StaticResource GhostBtn}"  Margin="0,0,8,0" IsEnabled="False"/>
          <Button x:Name="btnOpenFolder" Grid.Column="2" Content="Open Download Folder"
                  Style="{StaticResource GhostBtn}"/>
        </Grid>
      </Grid>
      </Grid>
    </Grid>
  </Border>
</Window>
'@

# ── XAML yükle ──────────────────────────────────────────────────────
$reader = New-Object System.Xml.XmlNodeReader $xaml
try {
    $window = [Windows.Markup.XamlReader]::Load($reader)
} catch {
    [System.Windows.Forms.MessageBox]::Show("XAML yüklenirken hata:`n$($_.Exception.Message)", "Hata", 'OK', 'Error')
    return
}

# ── WindowChrome ekle (PS kodundan; XAML'de namespace sorunu yaşamamak için) ──
try {
    $chrome = New-Object System.Windows.Shell.WindowChrome
    $chrome.CaptionHeight         = 36
    $chrome.ResizeBorderThickness = New-Object System.Windows.Thickness 6
    $chrome.CornerRadius          = New-Object System.Windows.CornerRadius 0
    $chrome.GlassFrameThickness   = New-Object System.Windows.Thickness 0
    $chrome.UseAeroCaptionButtons = $false
    [System.Windows.Shell.WindowChrome]::SetWindowChrome($window, $chrome)
} catch {
    # WindowChrome yüklenemezse custom title bar görsel olarak çalışır ama
    # Aero Snap / drag ivedi çalışmayabilir; yine de title bar görünür kalır.
}

# ── İsimlendirilmiş kontrolleri bul ─────────────────────────────────
$script:Controls = @{}
$xaml.SelectNodes("//*[@*[local-name()='Name']]") | ForEach-Object {
    $name = $_.GetAttribute('Name','http://schemas.microsoft.com/winfx/2006/xaml')
    if (-not $name) { $name = $_.Name }
    if ($name) {
        $ctrl = $window.FindName($name)
        if ($ctrl) { $script:Controls[$name] = $ctrl }
    }
}
# Tek tek de bağla (güvenli)
$named = @(
    'NavList','lblVersion','lblConnStatus',
    'navFetch','navInstalled','navDownloads','navSettings','navHistory',
    'lblPageTitle','lblPageSub','lblUrl',
    'lblFieldPackage','lblFieldArch','lblFieldRing','pageHeader',
    'btnTheme','btnLang',
    'cmbPackage','cmbArch','cmbRing','txtUrl','btnFetch',
    'fetchToolbar','installedToolbar','inputCard',
    'btnSelectAll','btnDeselectAll','btnDownloadAll','btnBrowse','btnClear','btnReset',
    'cmbInstalledRing','btnRescan','btnUpdateSelected','btnUninstallSelected',
    'lblInstalledCount','lblInstFetchStatus','txtInstalledSearch',
    'lblRingLabel','lblInstallLabel',
    'chkInstalledAll','chkShowSystemApps','radAllUsers','radCurrentUser',
    'ctxInstUninstall','ctxInstCopyPfn','ctxInstCopyName','ctxInstCopyVer','ctxInstOpenStore','ctxInstOpenFolder',
    'lvPackages','lvInstalled','pnlDownloads','pnlSettings','lvHistory',
    'chkAll',
    'ctxCopyName','ctxCopyVersion','ctxCopyUrl','ctxCopyStoreId',
    'ctxSelectVer','ctxFileInfo','ctxOpenUrl','ctxOpenStore','ctxOpenFolder','ctxToggle',
    'progMain','lblStatus',
    'btnDownload','btnInstall','btnOpenFolder',
    'lblDlPercent','progDownload','lblDlSpeed','lblDlEta','lblDlQueued','dlCards','txtLog',
    'cmbSettingsLang','lblDlFolder','btnChangeDlFolder','lblRuntime','btnApplySettings','cmbSettingsTheme','cmbSettingsArch','cmbSettingsRing',
    'txtTitleBar','btnMinimize','btnMaximize','btnClose',
    'lblSetGeneral','lblSetDownloads','lblSetAbout',
    'lblSetLang','lblSetLangSub','lblSetTheme','lblSetThemeSub',
    'lblSetDlFolder','lblSetArch','lblSetArchSub','lblSetRing','lblSetRingSub',
    'lblSetRuntimeHdr','lblSetTargetOS',
    'lblDlOverall','lblDlSpeedHdr','lblDlEtaHdr','lblDlQueuedHdr','lblInstallerLog'
)
foreach ($n in $named) {
    $c = $window.FindName($n)
    if ($c) { Set-Variable -Name $n -Value $c -Scope Script }
}

# ── Custom Title Bar button handlers ────────────────────────────────
# WindowChrome kullanıldığı için Windows standart minimize/maximize/close
# butonları yok. Burada kendi butonlarımızı bağlıyoruz.

# Title bar butonlarına "caption area içinde ama click alınır" flag'i ver.
# Aksi halde WindowChrome bu click'leri "drag window" olarak yutardı.
foreach ($btn in @($btnMinimize, $btnMaximize, $btnClose)) {
    if ($btn) {
        [System.Windows.Shell.WindowChrome]::SetIsHitTestVisibleInChrome($btn, $true)
    }
}

if ($btnMinimize) {
    $btnMinimize.Add_Click({
        $window.WindowState = [System.Windows.WindowState]::Minimized
    })
}
if ($btnMaximize) {
    $btnMaximize.Add_Click({
        if ($window.WindowState -eq [System.Windows.WindowState]::Maximized) {
            $window.WindowState = [System.Windows.WindowState]::Normal
        } else {
            $window.WindowState = [System.Windows.WindowState]::Maximized
        }
    })
    # Maximize/restore sırasında ikon değiştir (restore glyph: E923)
    $window.Add_StateChanged({
        if ($btnMaximize) {
            if ($window.WindowState -eq [System.Windows.WindowState]::Maximized) {
                $btnMaximize.Content = [char]0xE923  # Restore icon
                $btnMaximize.ToolTip = 'Restore'
            } else {
                $btnMaximize.Content = [char]0xE922  # Maximize icon
                $btnMaximize.ToolTip = 'Maximize'
            }
        }
    })
}
if ($btnClose) {
    $btnClose.Add_Click({ $window.Close() })
}
# Title bar'a çift tıklama ile maximize/restore (Windows standardı)
# NOT: WindowChrome zaten bunu caption area için otomatik hallediyor.

# Pencere yüklendiğinde WM_GETMINMAXINFO hook'unu kur
$window.Add_SourceInitialized({
    try { [MaximizeHelper]::Hook($window) } catch {}
})

# ─── Custom Dark Theme Dialog (tema ile uyumlu MessageBox yerine) ────────
# Farklı türler için renk/ikon:
#   Info    - mavi accent
#   Warning - turuncu/sarı
#   Error   - kırmızı
#   Question- mavi
# Döner: 'Yes' / 'No' / 'OK' / 'Cancel'
function Show-DarkDialog {
    param(
        [string]$Title   = 'Notice',
        [string]$Message = '',
        [ValidateSet('Info','Warning','Error','Question','Success')] [string]$Icon = 'Info',
        [ValidateSet('OK','OKCancel','YesNo','YesNoCancel')] [string]$Buttons = 'OK',
        [string]$Details = ''  # Opsiyonel ek detay (liste vb.)
    )

    # Renkler
    $cfg = switch ($Icon) {
        'Warning'  { @{ Color='#F59E0B'; Glyph=[char]0xE7BA } }   # Warning triangle
        'Error'    { @{ Color='#EF4444'; Glyph=[char]0xEA39 } }   # Error X
        'Question' { @{ Color='#64B4FF'; Glyph=[char]0xE9CE } }   # Question mark
        'Success'  { @{ Color='#22C55E'; Glyph=[char]0xE930 } }   # Check
        default    { @{ Color='#64B4FF'; Glyph=[char]0xE946 } }   # Info
    }

    $xamlText = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="DlgTitle" Background="Transparent" WindowStyle="None"
        ResizeMode="NoResize" AllowsTransparency="True"
        WindowStartupLocation="CenterOwner"
        SizeToContent="Height" Width="440"
        FontFamily="Segoe UI">
  <Border Background="{DynamicResource MenuBg}" BorderBrush="{DynamicResource InputBorder}" BorderThickness="1" CornerRadius="10">
    <Grid Margin="0">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <!-- Title bar (drag area) -->
      <Border x:Name="bdTitle" Grid.Row="0" Background="{DynamicResource HeaderBg}" CornerRadius="10,10,0,0" Padding="14,10">
        <TextBlock x:Name="tbTitle" Text="DLG_TITLE" Foreground="{DynamicResource TextPrimary}" FontSize="12" FontWeight="SemiBold"/>
      </Border>

      <!-- Content -->
      <Grid Grid.Row="1" Margin="20,18">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <TextBlock Grid.Column="0" x:Name="tbIcon" Text="?" FontFamily="Segoe MDL2 Assets"
                   FontSize="30" Foreground="#ICON_COLOR" VerticalAlignment="Top" Margin="0,0,16,0"/>
        <StackPanel Grid.Column="1">
          <TextBlock x:Name="tbMessage" Text="DLG_MSG" Foreground="{DynamicResource TextPrimary}" FontSize="12"
                     TextWrapping="Wrap" LineHeight="18"/>
          <TextBlock x:Name="tbDetails" Text="" Foreground="{DynamicResource TextSecondary}" FontSize="11"
                     TextWrapping="Wrap" LineHeight="16" Margin="0,8,0,0" Visibility="Collapsed"/>
        </StackPanel>
      </Grid>

      <!-- Buttons -->
      <Border Grid.Row="2" Background="{DynamicResource SidebarBrush}" CornerRadius="0,0,10,10" Padding="14,12">
        <StackPanel x:Name="spBtns" Orientation="Horizontal" HorizontalAlignment="Right"/>
      </Border>
    </Grid>
  </Border>
</Window>
"@

    $xamlText = $xamlText.Replace('DLG_TITLE',  [System.Security.SecurityElement]::Escape($Title))
    $xamlText = $xamlText.Replace('DLG_MSG',    [System.Security.SecurityElement]::Escape($Message))
    $xamlText = $xamlText.Replace('#ICON_COLOR', $cfg.Color)

    $dlgXaml = [xml]$xamlText
    $dlgReader = New-Object System.Xml.XmlNodeReader $dlgXaml
    $dlg = [Windows.Markup.XamlReader]::Load($dlgReader)
    $dlg.Owner = $window
    # Tema uyumu için - dialog ana pencere ResourceDictionary'sini paylaşsın
    foreach ($k in $window.Resources.Keys) {
        try { $dlg.Resources[$k] = $window.Resources[$k] } catch {}
    }

    $tbIcon    = $dlg.FindName('tbIcon')
    $tbMessage = $dlg.FindName('tbMessage')
    $tbDetails = $dlg.FindName('tbDetails')
    $spBtns    = $dlg.FindName('spBtns')
    $bdTitle   = $dlg.FindName('bdTitle')

    $tbIcon.Text = $cfg.Glyph
    $tbMessage.Text = $Message
    if (-not [string]::IsNullOrEmpty($Details)) {
        $tbDetails.Text = $Details
        $tbDetails.Visibility = 'Visible'
    }

    # Title bar drag
    $bdTitle.Add_MouseLeftButtonDown({ param($s,$e) if ($e.ChangedButton -eq 'Left') { $dlg.DragMove() } }.GetNewClosure())

    # Buton factory
    $script:__dlgResult = 'Cancel'
    $script:__dlgInstance = $dlg
    $mkBtn = {
        param($text, $val, $isPrimary)
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = $text
        $btn.MinWidth = 90
        $btn.Height = 30
        $btn.Margin = '4,0,0,0'
        $btn.Padding = '12,0'
        $btn.FontSize = 11
        $btn.BorderThickness = '1'
        $btn.Cursor = 'Hand'
        $btn.Tag = $val   # closure yerine Tag ile değer aktarımı
        if ($isPrimary) {
            $btn.Background   = [System.Windows.Media.BrushConverter]::new().ConvertFromString($cfg.Color)
            $btn.Foreground   = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#0B0B0F')
            $btn.BorderBrush  = [System.Windows.Media.BrushConverter]::new().ConvertFromString($cfg.Color)
            $btn.FontWeight   = 'SemiBold'
        } else {
            $btn.Background   = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#27272A')
            $btn.Foreground   = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#E4E4E7')
            $btn.BorderBrush  = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#3F3F46')
        }
        $btn.Add_Click({
            param($sender, $e)
            $script:__dlgResult = $sender.Tag
            try { $script:__dlgInstance.DialogResult = $true } catch {}
            $script:__dlgInstance.Close()
        })
        $spBtns.Children.Add($btn) | Out-Null
    }

    $tOK     = T 'DlgOK'
    $tCancel = T 'DlgCancel'
    $tYes    = T 'DlgYes'
    $tNo     = T 'DlgNo'
    switch ($Buttons) {
        'OK'          { & $mkBtn $tOK     'OK'     $true }
        'OKCancel'    { & $mkBtn $tCancel 'Cancel' $false; & $mkBtn $tOK  'OK'  $true }
        'YesNo'       { & $mkBtn $tNo     'No'     $false; & $mkBtn $tYes 'Yes' $true }
        'YesNoCancel' { & $mkBtn $tCancel 'Cancel' $false; & $mkBtn $tNo  'No'  $false; & $mkBtn $tYes 'Yes' $true }
    }

    [void]$dlg.ShowDialog()
    return $script:__dlgResult
}

# ─── UI Pump Helper - uzun süren senkron loop'larda UI'yı responsive tut ──
# WPF Dispatcher pump: pending UI mesajlarını işler ki pencere donmasın.
function Pump-Dispatcher {
    $frame = New-Object System.Windows.Threading.DispatcherFrame
    [System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
        [System.Windows.Threading.DispatcherPriority]::Background,
        [System.Action]{ $frame.Continue = $false }
    ) | Out-Null
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
}

# ── DataGrid kaynağı ────────────────────────────────────────────────
$script:Packages = New-Object System.Collections.ObjectModel.ObservableCollection[object]
$lvPackages.ItemsSource = $script:Packages

# ── CheckBox manuel tıklama izleme ──────────────────────────────────
# PackageItem.IsChecked INotifyPropertyChanged yayını yapıyor; her item'a abone
# olup IsChecked değişince Update-ActionButtonsState tetikliyoruz. Ayrıca
# ObservableCollection'a yeni item eklendiğinde otomatik abone oluyoruz.
$script:PackageItemPropChanged = {
    param($sender, $e)
    if ($e.PropertyName -eq 'IsChecked') {
        if (Get-Command Update-ActionButtonsState -ErrorAction SilentlyContinue) {
            Update-ActionButtonsState
        }
    }
}
$script:Packages.Add_CollectionChanged({
    param($sender, $e)
    if ($e.NewItems) {
        foreach ($it in $e.NewItems) {
            try { $it.add_PropertyChanged($script:PackageItemPropChanged) } catch {}
        }
    }
    if ($e.OldItems) {
        foreach ($it in $e.OldItems) {
            try { $it.remove_PropertyChanged($script:PackageItemPropChanged) } catch {}
        }
    }
    # Reset/Clear durumu da button state'ini etkiler
    if (Get-Command Update-ActionButtonsState -ErrorAction SilentlyContinue) {
        Update-ActionButtonsState
    }
})

# ── Paket listesi ────────────────────────────────────────────────────
$PackageList = ConvertFrom-Csv @'
Identity,Family
5319275A.WhatsAppDesktop,https://apps.microsoft.com/detail/9NKSQGP7F2NH
AppControl Manager,https://apps.microsoft.com/detail/9PNG1JDDTGP8
AMD.AMDRadeonSoftware,https://apps.microsoft.com/detail/9NZ1BJQN6BHL
Amazon.AmazonAppstore,https://apps.microsoft.com/detail/9NJHK44TTKSX
Blender,https://apps.microsoft.com/detail/9PP3C07GTVRH
Blender 3.6 LTS,https://apps.microsoft.com/detail/9PF6NVNS3F0P
Canonical.Ubuntu,https://apps.microsoft.com/detail/9PDXG5F8SCM2
Canonical.Ubuntu18.04,https://apps.microsoft.com/detail/9PN20MSR04DW
Canonical.Ubuntu20.04LTS,https://apps.microsoft.com/detail/9N6SVWS3RX71
Canonical.Ubuntu22.04LTS,https://apps.microsoft.com/detail/9PN7T3JFPRC6
Canonical.Ubuntu24.04LTS,https://apps.microsoft.com/detail/9NZ3KL0Z9NFR
Clipchamp.Clipchamp,https://apps.microsoft.com/detail/9P1J8S7CCWWT
CrystalDiskInfo,https://apps.microsoft.com/detail/XP8K4RGX25G3GM
Debian.DebianGNULinux,https://apps.microsoft.com/detail/9MSVKQC78PK6G
GIMP,https://apps.microsoft.com/detail/9pnsjclxdz0v
GitHub Repo Downloader,https://apps.microsoft.com/detail/9nxp5h39xz49
Intel® Graphics Command Center,https://apps.microsoft.com/detail/9PLFNLNT3G5G
Intel® Graphics Command Center (Beta),https://apps.microsoft.com/detail/9NMR79ZTJFTC
Intel® Graphics Software,https://apps.microsoft.com/detail/9P8K5G2MWW6Z
IrfanView,https://apps.microsoft.com/detail/9nl0r0jnnzm0
IrfanView64,https://apps.microsoft.com/detail/9pjz3btl5pv6
Microsoft.AV1VideoExtension,https://apps.microsoft.com/detail/9MVZQVXJBQ9V
Microsoft.BingNews,https://apps.microsoft.com/detail/9WZDNCRFHVFW
Microsoft.BingTranslator,https://apps.microsoft.com/detail/9WZDNCRFJ3PG
Microsoft.BingWeather,https://apps.microsoft.com/detail/9WZDNCRFJ3Q2
Microsoft.Copilot,https://apps.microsoft.com/detail/XP9CXNGPPJ97XX
Microsoft.Cortana,https://apps.microsoft.com/detail/9nblggh4nns1
Microsoft.D3DMappingLayers,https://apps.microsoft.com/detail/9NQPSL29BFFF
Microsoft.DesktopAppInstaller,https://apps.microsoft.com/detail/9NBLGGH4NNS1
Microsoft.DirectXRuntime,Microsoft.DirectXRuntime_8wekyb3d8bbwe
Microsoft.GamingServices,https://apps.microsoft.com/detail/9MWPM2CQNLHN
Microsoft.Getstarted,https://apps.microsoft.com/detail/9P7BP5VNWKX5
Microsoft.HEIFImageExtension,https://apps.microsoft.com/detail/9PMMSR1CGPWG
Microsoft.HEVCVideoExtension,https://apps.microsoft.com/detail/9N4WGH0Z6VHQ
Microsoft.Microsoft3DViewer,https://apps.microsoft.com/detail/9NBLGGH42THS
Microsoft.MicrosoftFamily,https://apps.microsoft.com/detail/9NBLGGH4RRL1
Microsoft.MicrosoftJournal,https://apps.microsoft.com/detail/9N318R854RHH
Microsoft.MicrosoftOfficeHub,https://apps.microsoft.com/detail/9WZDNCRD29V9
Microsoft.MicrosoftOneDrive,https://apps.microsoft.com/detail/9WZDNCRFJ1P3
Microsoft.MicrosoftPCManager,https://apps.microsoft.com/detail/9PM860492SZD
Microsoft.MicrosoftSolitaireCollection,https://apps.microsoft.com/detail/9WZDNCRFHWD2
Microsoft.MicrosoftStickyNotes,https://apps.microsoft.com/detail/9NBLGGH4QGHW
Microsoft.MinecraftEducation,https://apps.microsoft.com/detail/9NBLGGH4R2R6
Microsoft.MixedReality.Portal,https://apps.microsoft.com/detail/9NG1H8B3ZC7M
Microsoft.MPEG2VideoExtension,https://apps.microsoft.com/detail/9N95Q1ZZPMH4
Microsoft.MSPaint,https://apps.microsoft.com/detail/9PCFS5B6T72H
Microsoft.Office.Excel,https://apps.microsoft.com/detail/9WZDNCRFJBH3
Microsoft.Office.OneNote,https://apps.microsoft.com/detail/9WZDNCRFHVJL
Microsoft.Office.PowerPoint,https://apps.microsoft.com/detail/9WZDNCRFJBH1
Microsoft.Office.Word,https://apps.microsoft.com/detail/9WZDNCRFJB9S
Microsoft.OutlookForWindows,https://apps.microsoft.com/detail/9NRX63209R7B
Microsoft.Paint,Microsoft.Paint_8wekyb3d8bbwe
Microsoft.PhotosLegacy,https://apps.microsoft.com/detail/9NV2L4XVMCXM
Microsoft.PowerAutomateDesktop,https://apps.microsoft.com/detail/9NFTCH6J7FHV
Microsoft.PowerShell,https://apps.microsoft.com/detail/9MZ1SNWT0N5D
Microsoft.PowerToys,https://apps.microsoft.com/detail/XP89DCGQ3K6VLD
Microsoft.QuickAssist,https://apps.microsoft.com/detail/9P7BP5VNWKX5
Microsoft.RawImageExtension,https://apps.microsoft.com/detail/9NCTDW2W1BH8
Microsoft.RemoteDesktop,https://apps.microsoft.com/detail/9WZDNCRFJ3PS
Microsoft.ScreenSketch,https://apps.microsoft.com/detail/9MZ95KL8MR0L
Microsoft.Services.Store.Engagement,Microsoft.Services.Store.Engagement_8wekyb3d8bbwe
Microsoft.SkypeApp,https://apps.microsoft.com/detail/9WZDNCRFJ364
Microsoft.StorePurchaseApp,https://apps.microsoft.com/detail/9NBLGGH4LS1F
Microsoft.SysinternalsSuite,https://apps.microsoft.com/detail/9P7KNL5RWT25
Microsoft.Teams,https://apps.microsoft.com/detail/XP8BT8DW290MPQ
Microsoft.Todos,https://apps.microsoft.com/detail/9NBLGGH5R558
Microsoft.VP9VideoExtensions,https://apps.microsoft.com/detail/9N4D0MSMP0PT
Microsoft.VisualStudioCode,https://apps.microsoft.com/detail/XP9KHM4BK9FZ7Q
Microsoft.WebMediaExtensions,https://apps.microsoft.com/detail/9N5TDP8VCMHS
Microsoft.WebpImageExtension,https://apps.microsoft.com/detail/9PG2DK419DRG
Microsoft.Whiteboard,https://apps.microsoft.com/detail/9MSPC6MP8FM4
Microsoft.WinDbg,https://apps.microsoft.com/detail/9PGJGD53TN86
Microsoft.WindowsAlarms,https://apps.microsoft.com/detail/9WZDNCRFJ3PR
Microsoft.WindowsCalculator,https://apps.microsoft.com/detail/9WZDNCRFHVN5
Microsoft.WindowsCamera,https://apps.microsoft.com/detail/9WZDNCRFJBBG
Microsoft.Windows.Client.WebExperience,https://apps.microsoft.com/detail/9MSSGKG348SP
Microsoft.WindowsCommunicationsApps,https://apps.microsoft.com/detail/9WZDNCRFHVQM
Microsoft.WindowsConfigurationDesigner,https://apps.microsoft.com/detail/9NBLGGH4TX22
Microsoft.WindowsDefenderApplicationGuard,Microsoft.WindowsDefenderApplicationGuard_8wekyb3d8bbwe
Microsoft.WindowsDevHome,https://apps.microsoft.com/detail/9N8MHTPHNVGV
Microsoft.WindowsFeedbackHub,https://apps.microsoft.com/detail/9NBLGGH4R32N
Microsoft.WindowsHDRCalibration,https://apps.microsoft.com/detail/9N7F2SM5D1LR
Microsoft.WindowsNotepad,https://apps.microsoft.com/detail/9MSMLRH6LZF3
Microsoft.WindowsPhotos,https://apps.microsoft.com/detail/9WZDNCRFJBH4
Microsoft.WindowsScan,https://apps.microsoft.com/detail/9WZDNCRFJ3PV
Microsoft.WindowsSoundRecorder,https://apps.microsoft.com/detail/9WZDNCRFJ3P2
Microsoft.WindowsStore,https://apps.microsoft.com/detail/9WZDNCRFJBMP
Microsoft.WindowsSubsystemForAndroid,https://apps.microsoft.com/detail/9NJHK44TTKSX
Microsoft.WindowsSubsystemforLinux,https://apps.microsoft.com/detail/9P98Z79N76M8
Microsoft.WindowsTerminal,https://apps.microsoft.com/detail/9N0DX20HK701
Microsoft.Xbox.TCUI,https://apps.microsoft.com/detail/9NBLGGH5QR90
Microsoft.XboxApp,https://apps.microsoft.com/detail/9MV0B5HZVK9Z
Microsoft.XboxGamingOverlay,https://apps.microsoft.com/detail/9NZKPSTSNW4P
Microsoft.YourPhone,https://apps.microsoft.com/detail/9NMPJ99VJBWV
Microsoft.ZuneVideo,https://apps.microsoft.com/detail/9WZDNCRFJ3P2
Mozilla.Firefox,https://apps.microsoft.com/detail/9NZVDKPMR9RD
Netflix,https://apps.microsoft.com/detail/9wzdncrfj3tj
NVIDIA.NVIDIAControlPanel,https://apps.microsoft.com/detail/9NF8H0H7WMLT
PuTTY,https://apps.microsoft.com/detail/XPFNZKSKLBP7RJ
Python Install Manager,https://apps.microsoft.com/detail/9nq7512cxl7t
PythonSoftwareFoundation.Python.3.11,https://apps.microsoft.com/detail/9NRWMJP3717K
PythonSoftwareFoundation.Python.3.12,https://apps.microsoft.com/detail/9ncvdn91xzqp
PythonSoftwareFoundation.Python.3.13,https://apps.microsoft.com/detail/9PNR1N2PRH88
Rufus,https://apps.microsoft.com/detail/9pc3h3v7q9ch
SpotifyAB.SpotifyMusic,https://apps.microsoft.com/detail/9NCBCSZSJRSB
Telegram Desktop,https://apps.microsoft.com/detail/9nztwsqntd0s
Telegram for Windows (Unigram),https://apps.microsoft.com/detail/9n97zckpd60q
VLC,https://apps.microsoft.com/detail/XPDM1ZW6815MQM
VLC UWP,https://apps.microsoft.com/detail/9NBLGGH4VVNH
Visual Studio Code - Insiders,https://apps.microsoft.com/detail/XP8LFCZM790F6B
Visual Studio Community,https://apps.microsoft.com/detail/XPDCFJDKLZJLP8
Zoom Workplace,https://apps.microsoft.com/detail/XP99J3KP4XZ4VV
'@

# ComboBox'a paket listesini yükle (contains araması için)
$script:AllPackageIdentities = @($PackageList | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Identity) } | ForEach-Object { $_.Identity })
foreach ($id in $script:AllPackageIdentities) { [void]$cmbPackage.Items.Add($id) }

# cmbPackage TextChanged — contains araması
$script:ComboSuppressFilter = $false
$cmbPackage.Add_SelectionChanged({
    if ($script:ComboSuppressFilter) { return }
    if ($cmbPackage.SelectedItem -and -not [string]::IsNullOrWhiteSpace($cmbPackage.SelectedItem.ToString())) {
        if ($txtUrl) { $txtUrl.Clear() }
    }
})

# Enter tuşuyla fetch tetikle
$cmbPackage.Add_KeyDown({
    param($s, $e)
    if ($e.Key -eq [System.Windows.Input.Key]::Return -or $e.Key -eq [System.Windows.Input.Key]::Enter) {
        $btnFetch.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
    }
})

$txtUrl.Add_KeyDown({
    param($s, $e)
    if ($e.Key -eq [System.Windows.Input.Key]::Return -or $e.Key -eq [System.Windows.Input.Key]::Enter) {
        $btnFetch.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
    }
})

$cmbPackage.Add_KeyUp({
    if ($script:ComboSuppressFilter) { return }
    $typed = $cmbPackage.Text
    if ([string]::IsNullOrEmpty($typed)) {
        $script:ComboSuppressFilter = $true
        $cmbPackage.Items.Clear()
        foreach ($id in $script:AllPackageIdentities) { [void]$cmbPackage.Items.Add($id) }
        $script:ComboSuppressFilter = $false
        return
    }
    $filtered = @($script:AllPackageIdentities | Where-Object { $_ -match [regex]::Escape($typed) })
    $script:ComboSuppressFilter = $true
    $sel = $cmbPackage.SelectionStart
    $cmbPackage.Items.Clear()
    foreach ($id in $filtered) { [void]$cmbPackage.Items.Add($id) }
    $cmbPackage.Text = $typed
    $cmbPackage.SelectionStart = $sel
    $script:ComboSuppressFilter = $false
    if ($filtered.Count -gt 0 -and -not $cmbPackage.IsDropDownOpen) {
        $cmbPackage.IsDropDownOpen = $true
    }
})

# ── Yardımcılar ─────────────────────────────────────────────────────
function Set-Status([string]$msg) {
    if ($lblStatus) { $lblStatus.Text = $msg }
}
function Format-Size([long]$bytes) {
    if ($bytes -le 0) { return '-' }
    if ($bytes -ge 1GB) { return ('{0:N2} GB' -f ($bytes / 1GB)) }
    if ($bytes -ge 1MB) { return ('{0:N2} MB' -f ($bytes / 1MB)) }
    if ($bytes -ge 1KB) { return ('{0:N0} KB' -f ($bytes / 1KB)) }
    return "$bytes B"
}

# Tema'ya göre primary metin rengi döndür
function Get-PrimaryFgBrush {
    $hex = if ($script:CurrentTheme -eq 'Light') { '#18181B' } else { '#F4F4F5' }
    return New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex))
}
function Set-StatusBadge {
    param([object]$item, [string]$text, [string]$bgHex = '#27272A', [string]$fgHex = '#A1A1AA')
    $item.Status   = $text
    # Light temada badge arka planını daha açık, yazıyı koyu yap
    if ($script:CurrentTheme -eq 'Light') {
        # Koyu arka planları açık tona çevir, sarı/yeşil yazıları koyu yap
        $bgHex = switch -Wildcard ($bgHex) {
            '#2D2612' { '#FEF3C7' }  # sarı bg -> açık sarı
            '#14532D' { '#DCFCE7' }  # yeşil bg -> açık yeşil
            '#450A0A' { '#FEE2E2' }  # kırmızı bg -> açık kırmızı
            '#1E3A5F' { '#DBEAFE' }  # mavi bg -> açık mavi
            '#27272A' { '#F4F4F5' }  # gri bg -> açık gri
            '#2A2419' { '#FEF3C7' }  # amber bg -> açık amber
            default   { '#F4F4F5' }
        }
        $fgHex = switch -Wildcard ($fgHex) {
            '#FDE68A' { '#92400E' }  # sarı -> koyu amber
            '#86EFAC' { '#14532D' }  # yeşil -> koyu yeşil
            '#FCA5A5' { '#991B1B' }  # kırmızı -> koyu kırmızı
            '#64B4FF' { '#1D4ED8' }  # mavi -> koyu mavi
            '#A1A1AA' { '#52525B' }  # gri -> koyu gri
            '#71717A' { '#3F3F46' }  # gri -> daha koyu gri
            '#22C55E' { '#15803D' }  # yeşil -> koyu yeşil
            '#A5B4FC' { '#4338CA' }  # indigo -> koyu indigo
            default   { '#18181B' }
        }
    }
    $item.StatusBg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($bgHex))
    $item.StatusFg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($fgHex))
}
function Update-ActionButtonsState {
    $totalCount = $script:Packages.Count
    $selCount   = ($script:Packages | Where-Object { $_.IsChecked }).Count
    $btnDownload.IsEnabled = ($selCount -gt 0)
    # Install her zaman aktif: kullanıcı klasör seçebiliyor (boş liste olsa bile)
    $btnInstall.IsEnabled  = $true

    # ── chkAll (header checkbox) durumunu senkronize et ──────────────
    # _suppressHeader bayrağı ile chkAll.Add_Click döngüsel tetiklemesini önle
    if ($chkAll -and -not $script:_suppressHeader) {
        $script:_suppressHeader = $true
        try {
            if ($totalCount -eq 0) {
                $chkAll.IsChecked = $false
            } elseif ($selCount -eq 0) {
                $chkAll.IsChecked = $false
            } elseif ($selCount -eq $totalCount) {
                $chkAll.IsChecked = $true
            } else {
                # Kısmi seçim: indeterminate (null) göster
                $chkAll.IsChecked = $null
            }
        } catch {}
        $script:_suppressHeader = $false
    }
}

# ── Dil uygula ──────────────────────────────────────────────────────
function Apply-Language {
    $s = $script:Strings[$script:Lang]
    $script:window.Title    = $s.AppTitle
    if ($script:txtTitleBar) { $script:txtTitleBar.Text = $s.AppTitle }
    $navFetch.Text          = $s.NavFetch
    $navInstalled.Text      = $s.NavInstalled
    $navDownloads.Text      = $s.NavDownloads
    $navSettings.Text       = $s.NavSettings
    $navHistory.Text        = $s.NavHistory
    $lblUrl.Text            = $s.LblUrl
    if ($lblFieldPackage) { $lblFieldPackage.Text = $s.LblFieldPackage }
    if ($lblFieldArch)    { $lblFieldArch.Text    = $s.LblFieldArch }
    if ($lblFieldRing)    { $lblFieldRing.Text    = $s.LblFieldRing }
    $btnFetch.Content       = $s.BtnFetch
    $btnSelectAll.Content   = $s.BtnSelectAll
    $btnDeselectAll.Content = $s.BtnDeselectAll
    $btnDownloadAll.Content = $s.BtnDownloadAll
    $btnBrowse.Content      = $s.BtnBrowse
    $btnClear.Content       = $s.BtnClear
    $btnReset.Content       = $s.BtnReset
    $btnDownload.Content    = $s.BtnDownload
    $btnInstall.Content     = $s.BtnInstall
    $btnOpenFolder.Content  = $s.BtnOpenFolder
    $btnLang.Content        = $s.BtnLang
    $lblConnStatus.Text     = $s.LblConn
    if ($lblStatus.Text -eq 'Ready' -or $lblStatus.Text -eq 'Hazır') {
        $lblStatus.Text = $s.StatusReady
    }

    # ── Yüklü Uygulamalar sekmesi ──
    if ($btnUninstallSelected) { $btnUninstallSelected.Content = $s.BtnUninstallSelected }
    if ($btnUpdateSelected)    { $btnUpdateSelected.Content    = $s.BtnUpdateSelected }
    if ($btnRescan)            { $btnRescan.Content            = $s.BtnRescan }
    if ($chkInstalledAll)      { $chkInstalledAll.Content      = $s.ChkSelectAllInst }
    if ($chkShowSystemApps)    { $chkShowSystemApps.Content    = $s.ChkShowSystemApps }
    if ($lblRingLabel)         { $lblRingLabel.Text            = $s.LblRing }
    if ($lblInstallLabel)      { $lblInstallLabel.Text         = $s.LblInstall }
    if ($radAllUsers)          { $radAllUsers.Content          = $s.RadAllUsers }
    if ($radCurrentUser)       { $radCurrentUser.Content       = $s.RadCurrentUser }

    # DataGrid sütun başlıkları (lvHistory - Geçmiş)
    if ($lvHistory -and $lvHistory.Columns.Count -ge 4) {
        $lvHistory.Columns[0].Header = $s.ColTime
        $lvHistory.Columns[1].Header = $s.ColPackage
        $lvHistory.Columns[2].Header = $s.ColSize
        $lvHistory.Columns[3].Header = $s.ColResult
    }
    # DataGrid sütun başlıkları (lvInstalled - Yüklü Uygulamalar)
    if ($lvInstalled -and $lvInstalled.Columns.Count -ge 5) {
        # 0: Checkbox (header'sız), 1: Application, 2: Installed, 3: Store, 4: Status
        $lvInstalled.Columns[1].Header = $s.ColApplication
        $lvInstalled.Columns[2].Header = $s.ColInstalled
        $lvInstalled.Columns[3].Header = $s.ColStore
        $lvInstalled.Columns[4].Header = $s.ColStatus
    }
    # Fetch tab'da da paket sütunlarını çevir (lvPackages)
    if ($lvPackages -and $lvPackages.Columns.Count -ge 5) {
        # Genelde: 0:CB, 1:Package, 2:Version, 3:Size, 4:Status
        # Sadece Status header'ını çevir (diğerleri zaten teknik)
        $lvPackages.Columns[4].Header = $s.ColStatus
    }

    # ── Mevcut listedeki item'ların Status badge'lerini yeni dile çevir ──
    # Dil toggle edildiğinde önceden kaydedilmiş 'UPDATE AVAILABLE' gibi
    # değerleri 'GÜNCELLEME VAR' karşılığına haritalıyoruz.
    if ($script:InstalledApps) {
        $badgeMap = @{
            'UP TO DATE'       = $s.BadgeUpToDate
            'GÜNCEL'           = $s.BadgeUpToDate
            'UPDATE AVAILABLE' = $s.BadgeUpdateAvailable
            'GÜNCELLEME VAR'   = $s.BadgeUpdateAvailable
            'AHEAD'            = $s.BadgeAhead
            'İLERİDE'          = $s.BadgeAhead
            'CHECKING'         = $s.BadgeChecking
            'KONTROL EDİLİYOR' = $s.BadgeChecking
            'SYSTEM'           = $s.BadgeSystem
            'SİSTEM'           = $s.BadgeSystem
            'N/A'              = $s.BadgeNA
            'YOK'              = $s.BadgeNA
            'UNKNOWN'          = $s.BadgeUnknown
            'BİLİNMİYOR'       = $s.BadgeUnknown
            'READY'            = $s.BadgeReady
            'HAZIR'            = $s.BadgeReady
            'QUEUED'           = $s.BadgeQueued
            'KUYRUKTA'         = $s.BadgeQueued
            'EXISTS'           = $s.BadgeExists
            'MEVCUT'           = $s.BadgeExists
            'COMPLETE'         = $s.BadgeComplete
            'TAMAMLANDI'       = $s.BadgeComplete
        }
        foreach ($item in $script:InstalledApps) {
            if ($item.Status -and $badgeMap.ContainsKey($item.Status)) {
                $item.Status = $badgeMap[$item.Status]
            }
        }
        foreach ($item in $script:Packages) {
            if ($item.Status -and $badgeMap.ContainsKey($item.Status)) {
                $item.Status = $badgeMap[$item.Status]
            }
        }
    }

    # ── Settings sekmesi statik metinler ──
    # XAML'de sabit yazılmış İngilizce metinler PowerShell'den güncellenemez
    # (no x:Name), bu yüzden Apply-Language'den Settings tab'ı için
    # dinamik metin güncellemesi Apply-SettingsTabTexts ile yapılıyor.
    Apply-SettingsTabTexts

    Apply-PageHeader
}

# Settings sekmesindeki adlandırılmamış TextBlock'ları güncelle
function Apply-SettingsTabTexts {
    $s = $script:Strings[$script:Lang]
    # Apply butonu
    if ($btnApplySettings) { $btnApplySettings.Content = $s.SetApplyBtn }

    # Settings - Genel bölüm
    if ($lblSetGeneral)  { $lblSetGeneral.Text  = $s.SetGeneral }
    if ($lblSetDownloads){ $lblSetDownloads.Text = $s.SetDownloads }
    if ($lblSetAbout)    { $lblSetAbout.Text     = $s.SetAbout }
    if ($lblSetLang)     { $lblSetLang.Text      = $s.SetLangLabel }
    if ($lblSetLangSub)  { $lblSetLangSub.Text   = $s.SetLangSub }
    if ($lblSetTheme)    { $lblSetTheme.Text     = $s.SetThemeLabel }
    if ($lblSetThemeSub) { $lblSetThemeSub.Text  = $s.SetThemeSub }
    if ($lblSetDlFolder) { $lblSetDlFolder.Text  = $s.SetDlFolderLabel }
    if ($lblSetArch)     { $lblSetArch.Text      = $s.SetArchLabel }
    if ($lblSetArchSub)  { $lblSetArchSub.Text   = $s.SetArchSub }
    if ($lblSetRing)     { $lblSetRing.Text      = $s.SetRingLabel }
    if ($lblSetRingSub)  { $lblSetRingSub.Text   = $s.SetRingSub }
    if ($lblSetRuntimeHdr) { $lblSetRuntimeHdr.Text = $s.SetRuntimeLabel }
    if ($lblSetTargetOS) { $lblSetTargetOS.Text  = $s.SetTargetOSLabel }

    # Downloads sekmesi başlıkları
    if ($lblDlOverall)   { $lblDlOverall.Text    = $s.DlOverallProgress }
    if ($lblDlSpeedHdr)  { $lblDlSpeedHdr.Text   = $s.DlSpeed }
    if ($lblDlEtaHdr)    { $lblDlEtaHdr.Text     = $s.DlETA }
    if ($lblDlQueuedHdr) { $lblDlQueuedHdr.Text  = $s.DlQueued }
    if ($lblInstallerLog){ $lblInstallerLog.Text  = $s.DlInstallerLog }

    # Change klasör butonu
    if ($btnChangeDlFolder) { $btnChangeDlFolder.Content = if ($s.ContainsKey('BtnChangeDlFolder')) { $s.BtnChangeDlFolder } else { if ($script:Lang -eq 'TR') { 'Değiştir' } else { 'Change' } } }

    # Downloads log başlangıç metni
    if ($txtLog -and ([string]::IsNullOrEmpty($txtLog.Text) -or $txtLog.Text -eq 'No activity yet.' -or $txtLog.Text -eq 'Henüz işlem yok.')) {
        $txtLog.Text = $s.DlNoActivity
    }
}

function Apply-PageHeader {
    $s = $script:Strings[$script:Lang]
    switch ($NavList.SelectedIndex) {
        0 { $lblPageTitle.Text = $s.PageFetch;     $lblPageSub.Text = $s.PageFetchSub }
        1 { $lblPageTitle.Text = $s.PageInstalled; $lblPageSub.Text = $s.PageInstSub }
        2 { $lblPageTitle.Text = $s.PageDownloads; $lblPageSub.Text = $s.PageDlSub }
        3 { $lblPageTitle.Text = $s.PageSettings;  $lblPageSub.Text = $s.PageSetSub }
        4 { $lblPageTitle.Text = $s.PageHistory;   $lblPageSub.Text = $s.PageHistSub }
    }
    # Fetch sekmesinde başlığı gizle - input kart kendi etiketleriyle yeterince açıklayıcı
    if ($pageHeader) {
        $pageHeader.Visibility = if ($NavList.SelectedIndex -eq 0) { 'Collapsed' } else { 'Visible' }
    }
}

# ── Sekme fonksiyonları ─────────────────────────────────────────────
$script:History = New-Object System.Collections.ObjectModel.ObservableCollection[object]

function Update-InstalledActionButtons {
    $selCount = ($script:InstalledApps | Where-Object { $_.IsChecked }).Count
    if ($btnUninstallSelected) { $btnUninstallSelected.IsEnabled = ($selCount -gt 0) }
    # Update Selected için: en az 1 seçili VE 'UPDATE AVAILABLE' olmalı
    $updatable = @($script:InstalledApps | Where-Object {
        $_.IsChecked -and $_.Status -eq (T 'BadgeUpdateAvailable')
    }).Count
    if ($btnUpdateSelected) { $btnUpdateSelected.IsEnabled = ($updatable -gt 0) }
}

function Load-InstalledApps {
    $script:InstalledApps = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    $lvInstalled.ItemsSource = $script:InstalledApps

    # Manuel checkbox tıklamalarını izle - Uninstall/Update butonlarını günceller
    $script:InstalledItemPropChanged = {
        param($sender, $e)
        if ($e.PropertyName -eq 'IsChecked') {
            if (Get-Command Update-InstalledActionButtons -ErrorAction SilentlyContinue) {
                Update-InstalledActionButtons
            }
        }
    }
    $script:InstalledApps.Add_CollectionChanged({
        param($sender, $e)
        if ($e.NewItems) {
            foreach ($it in $e.NewItems) {
                try { $it.add_PropertyChanged($script:InstalledItemPropChanged) } catch {}
            }
        }
        if ($e.OldItems) {
            foreach ($it in $e.OldItems) {
                try { $it.remove_PropertyChanged($script:InstalledItemPropChanged) } catch {}
            }
        }
        if (Get-Command Update-InstalledActionButtons -ErrorAction SilentlyContinue) {
            Update-InstalledActionButtons
        }
    })

    if ($lblInstalledCount) { $lblInstalledCount.Text = (T 'StatusScanning') }
    if ($lblInstFetchStatus) { $lblInstFetchStatus.Text = "" }

    $systemPkgPatterns = 'LanguageExperiencePack|LanguageFeatures|WinAppRuntime|WindowsAppRuntime|MicrosoftCorporationII\.WinAppRuntime|Microsoft\.SecHealthUI|Microsoft\.SecHealth|Windows\.CBSPreview|NcsiUwpApp|DesktopAppInstaller|Microsoft\.DesktopAppInstaller|Microsoft\.Copilot|Microsoft\.549981C3F5F10|Microsoft\.Windows\.Cortana|Microsoft\.Winget\.|Microsoft\.UI\.Xaml|Microsoft\.VCLibs|Microsoft\.NET\.Native|Microsoft\.DirectXRuntime|Microsoft\.Services\.Store|Microsoft\.AsyncTextService|Microsoft\.BioEnrollment|Microsoft\.CredDialogHost|Microsoft\.ECApp|Microsoft\.LockApp|Microsoft\.MicrosoftEdge\.Stable|Microsoft\.Windows\.Apprep|Microsoft\.Windows\.AssignedAccessLockApp|Microsoft\.Windows\.CallingShellApp|Microsoft\.Windows\.CapturePicker|Microsoft\.Windows\.CloudExperienceHost|Microsoft\.Windows\.ContentDeliveryManager|Microsoft\.Windows\.Holographic|Microsoft\.Windows\.NarratorQuickStart|Microsoft\.Windows\.OOBENetworkCaptivePortal|Microsoft\.Windows\.OOBENetworkConnectionFlow|Microsoft\.Windows\.ParentalControls|Microsoft\.Windows\.PeopleExperienceHost|Microsoft\.Windows\.PinningConfirmationDialog|Microsoft\.Windows\.PrintQueueActionCenter|Microsoft\.Windows\.SecHealthUI|Microsoft\.Windows\.ShellExperienceHost|Microsoft\.Windows\.StartMenuExperienceHost|Microsoft\.Windows\.XGpuEjectDialog|Microsoft\.XboxGameCallableUI|Windows\.CBSPreview|Windows\.PrintDialog'

    try {
        $seen = @{}   # PFN -> en yüksek [Version]
        $apps = [System.Collections.ArrayList]@()
        $appMap = @{}  # PFN -> PSCustomObject (güncelleme için)
        $showSystem = $false
        if ($chkShowSystemApps -and $chkShowSystemApps.IsChecked) { $showSystem = $true }

        # GUID-only paket adları için regex (örn. "1527c705-839a-4832-9118-...")
        $guidPattern = '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}'
        # Microsoft publisher imzaları
        $msPublishers = 'CN=Microsoft Corporation, O=Microsoft Corporation|CN=Microsoft Windows|CN=Windows Phone'

        $allUserApps = Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue | Where-Object {
            $_.IsFramework -eq $false -and
            -not [string]::IsNullOrWhiteSpace($_.PackageFamilyName)
        }

        foreach ($a in $allUserApps) {
            $key = $a.PackageFamilyName

            # Sistem paketi mi?
            $isSystem = $false
            # 1) Açık pattern listesi
            if ($key -match $systemPkgPatterns -or $a.Name -match $systemPkgPatterns) { $isSystem = $true }
            # 2) GUID-only adlar (sistem container'ları)
            if (-not $isSystem -and $a.Name -match $guidPattern) { $isSystem = $true }
            # 3) SignatureKind = System (Windows builtin'leri)
            if (-not $isSystem) {
                try {
                    if ($a.SignatureKind -eq 'System') { $isSystem = $true }
                } catch {}
            }
            # 4) Microsoft publisher + InstallLocation altında "SystemApps" varsa
            if (-not $isSystem -and $a.InstallLocation -and $a.InstallLocation -match 'SystemApps|WindowsApps\\Microsoft\.') {
                if ($a.Publisher -match 'Microsoft' -and $a.IsBundle -eq $false) {
                    if ($a.InstallLocation -match '\\SystemApps\\') { $isSystem = $true }
                }
            }

            if ($isSystem -and -not $showSystem) { continue }

            # Aynı PFN için en yüksek versiyonu tut
            $curVer = try { [Version]$a.Version } catch { [Version]'0.0.0.0' }
            if ($seen.ContainsKey($key)) {
                if ($curVer -gt $seen[$key]) {
                    $seen[$key] = $curVer
                    $appMap[$key].Version = $curVer.ToString()
                }
                continue
            }

            $seen[$key] = $curVer
            $entry = [PSCustomObject]@{
                Name              = $a.Name
                Version           = $curVer.ToString()
                PackageFamilyName = $key
                Architecture      = if ($a.Architecture) { $a.Architecture } else { 'Unknown' }
                StoreVersion      = '...'
                IsSystem          = $isSystem
            }
            [void]$apps.Add($entry)
            $appMap[$key] = $entry
        }
        $apps = $apps | Sort-Object @{E={$_.IsSystem}}, Name

        foreach ($app in $apps) {
            $item = New-Object PackageItem
            $item.FileName = if (-not [string]::IsNullOrWhiteSpace($app.Name)) { $app.Name } else { ($app.PackageFamilyName -split '_')[0] }
            $item.Version  = $app.Version
            $item.SizeText = '...'   # Store version — async olarak doldurulacak
            $item.Url      = $app.PackageFamilyName
            if ($app.IsSystem) {
                Set-StatusBadge $item (T 'BadgeSystem') '#1E1B4B' '#A5B4FC'
                $item.RowFg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString(
                    $(if ($script:CurrentTheme -eq 'Light') { '#52525B' } else { '#A1A1AA' })
                ))
            } else {
                Set-StatusBadge $item (T 'BadgeChecking') '#27272A' '#A1A1AA'
                $item.RowFg = Get-PrimaryFgBrush
            }
            $item.IsChecked = $false
            $script:InstalledApps.Add($item)
        }

        if ($lblInstalledCount) {
            $lblInstalledCount.Text = ((T 'StatusAppsFound') -f $apps.Count)
        }
        Set-Status ((T 'StatusInstFound') -f $apps.Count)

        # Store versiyonlarını arka planda çek (paralel runspace'ler)
        $ring = if ($cmbInstalledRing -and $cmbInstalledRing.SelectedItem) {
            switch ($cmbInstalledRing.SelectedItem.Content) {
                'Retail'{'Retail'}; 'Preview'{'RP'}; 'Fast'{'WIF'}; 'Slow'{'WIS'}; default{'Retail'}
            }
        } else { 'Retail' }

        # Shared dict: PFN -> Store version. Worker'lar yazar, UI timer okur.
        $script:instStoreDict = [System.Collections.Concurrent.ConcurrentDictionary[string,string]]::new()
        $script:instStoreRing = $ring

        # RunspacePool - 8 paralel istek (rg-adguard'ı aşırı yormamak için)
        $poolMax = [Math]::Min($apps.Count, 8)
        if ($poolMax -lt 1) { $poolMax = 1 }
        $script:instStorePool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, $poolMax)
        $script:instStorePool.Open()
        $script:instStoreRunspaces = [System.Collections.ArrayList]::new()
        # Sistem app'leri için Store sürümü sorgulamayız - atla, dict'e direkt 'N/A' yaz
        $appsToCheck = @($apps | Where-Object { -not $_.IsSystem })
        foreach ($sysApp in @($apps | Where-Object { $_.IsSystem })) {
            $script:instStoreDict[$sysApp.PackageFamilyName] = 'N/A'
        }
        $script:instStoreTotal = $appsToCheck.Count

        foreach ($app in $appsToCheck) {
            $ps = [System.Management.Automation.PowerShell]::Create()
            $ps.RunspacePool = $script:instStorePool
            [void]$ps.AddScript({
                param($pfn, $ring, $sharedDict)
                [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
                try {
                    # PFN'den baseName çıkar: "Microsoft.ScreenSketch_8wekyb3d8bbwe" -> "Microsoft.ScreenSketch"
                    # Publisher hash'i (8wekyb3d8bbwe) genelde son 13 karakter, _ ile ayrılmış
                    $pfnParts = $pfn -split '_'
                    $expectedBase = if ($pfnParts.Count -ge 1) { $pfnParts[0] } else { $pfn }

                    $enc  = [Uri]::EscapeDataString($pfn)
                    $body = "type=PackageFamilyName&url=$enc&ring=$ring&lang=en-US"
                    $bb   = [System.Text.Encoding]::UTF8.GetBytes($body)
                    $req  = [System.Net.HttpWebRequest]::Create('https://store.rg-adguard.net/api/GetFiles')
                    $req.Method      = 'POST'
                    $req.ContentType = 'application/x-www-form-urlencoded'
                    $req.ContentLength = $bb.Length
                    $req.Timeout     = 20000
                    $req.UserAgent   = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36'
                    $req.Referer     = 'https://store.rg-adguard.net/'
                    $req.Accept      = 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8'
                    $req.Headers.Add('Accept-Language', 'en-US,en;q=0.5')
                    $rs = $req.GetRequestStream(); $rs.Write($bb,0,$bb.Length); $rs.Close()
                    $resp = $req.GetResponse()
                    $rdr  = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
                    $html = $rdr.ReadToEnd(); $rdr.Close(); $resp.Close()
                    $links = [regex]::Matches($html, '<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')

                    # Bu app için tüm versiyon kandidatlarını topla (sadece ana paket - dep değil)
                    # Filtre: dosya adının BaseName'i tam olarak $expectedBase'e eşit olmalı
                    $candidates = @()
                    foreach ($lk in $links) {
                        $fn = $lk.Groups[2].Value.Trim()
                        if ($fn -match 'BlockMap|\.eappx|\.emsix') { continue }
                        if ($fn -notmatch '\.(appx|appxbundle|msix|msixbundle)$') { continue }
                        $fnParts = $fn -split '_'; if ($fnParts.Count -lt 2) { continue }
                        # KRİTİK: Dosya adının ilk parçası (BaseName) installed app'in BaseName'i
                        # ile EŞ olmalı. Aksi halde dependency olabilir.
                        if ($fnParts[0] -ne $expectedBase) { continue }

                        $vstr = $fnParts[1]
                        try {
                            $v = [Version]$vstr
                            $isBundle = $fn -match '\.(appxbundle|msixbundle)$'
                            $candidates += [PSCustomObject]@{
                                FileName = $fn
                                Version  = $v
                                VerStr   = $vstr
                                IsBundle = $isBundle
                            }
                        } catch {}
                    }

                    # Önce bundle'lara öncelik ver (Store'un dağıttığı format)
                    $best = $null
                    $bundles = @($candidates | Where-Object { $_.IsBundle })
                    if ($bundles.Count -gt 0) {
                        $best = $bundles | Sort-Object Version -Descending | Select-Object -First 1
                    } else {
                        $best = $candidates | Sort-Object Version -Descending | Select-Object -First 1
                    }

                    if ($best) {
                        $sharedDict[$pfn] = $best.VerStr
                    } else {
                        $sharedDict[$pfn] = 'N/A'
                    }
                } catch {
                    $sharedDict[$pfn] = 'N/A'
                }
            })
            [void]$ps.AddParameters(@{ pfn=$app.PackageFamilyName; ring=$ring; sharedDict=$script:instStoreDict })
            $handle = $ps.BeginInvoke()
            [void]$script:instStoreRunspaces.Add([PSCustomObject]@{ PS=$ps; Handle=$handle; PFN=$app.PackageFamilyName })
        }

        # UI timer - her tick'te shared dict'i okuyup item'ları güncelle
        $script:instStoreTimer = New-Object System.Windows.Threading.DispatcherTimer
        $script:instStoreTimer.Interval = [TimeSpan]::FromMilliseconds(300)
        $script:instStoreTimer.Add_Tick({
            # Bitmiş runspace'leri topla
            $completed = @($script:instStoreRunspaces | Where-Object { $_.Handle.IsCompleted })
            foreach ($rs in $completed) {
                try { $rs.PS.EndInvoke($rs.Handle) | Out-Null } catch {}
                try { $rs.PS.Dispose() } catch {}
                [void]$script:instStoreRunspaces.Remove($rs)
            }

            # Shared dict'ten UI'ı güncelle (sadece hala '...' olanları)
            foreach ($item in $script:InstalledApps) {
                if ($item.SizeText -ne '...') { continue }  # zaten işlendi
                if ($item.Status -eq 'SYSTEM') {
                    # Sistem app'lerini atla, sadece SizeText'i güncelle
                    $item.SizeText = 'N/A'
                    continue
                }
                $pfn = $item.Url
                $sv = $null
                if ($script:instStoreDict.TryGetValue($pfn, [ref]$sv) -and $sv) {
                    $item.SizeText = $sv
                    if ($sv -eq 'N/A' -or [string]::IsNullOrEmpty($sv)) {
                        Set-StatusBadge $item (T 'BadgeNA') '#27272A' '#71717A'
                        $item.RowFg = Get-PrimaryFgBrush
                        $item.IsChecked = $false
                    } else {
                        try {
                            $iv  = [Version]$item.Version
                            $svv = [Version]$sv

                            # ── Versiyon şema farkı tespiti ──────────────────────────
                            # Microsoft Store bazı uygulamalar için iki farklı versiyon şeması
                            # kullanır:
                            #   - Get-AppxPackage Version (manifest'teki Identity Version)
                            #     örn: ScreenSketch -> 11.2602.47.0
                            #   - Bundle dosya adı (Store'un dağıttığı paket)
                            #     örn: Microsoft.ScreenSketch_2022.2602.47.0_neutral_~.msixbundle
                            # Bu durumda Major'ler farklı (11 vs 2022) ama Minor.Build.Revision
                            # aynı şemada. Major farkı çok büyükse (>100) Major'ü atla, sadece
                            # Minor.Build.Revision karşılaştır.
                            $majorDiff = [Math]::Abs($iv.Major - $svv.Major)
                            if ($majorDiff -gt 100) {
                                # Farklı şema - Minor.Build.Revision karşılaştır
                                # [Version]'in 0.X.Y.Z gibi major=0 yapma kuralı yok, manuel
                                $ivCmp  = [Version]::new(0, $iv.Minor,  $iv.Build,  $iv.Revision)
                                $svvCmp = [Version]::new(0, $svv.Minor, $svv.Build, $svv.Revision)
                                if ($ivCmp -lt $svvCmp) {
                                    Set-StatusBadge $item (T 'BadgeUpdateAvailable') '#2D2612' '#FDE68A'
                                    $item.RowFg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString(
                                        $(if ($script:CurrentTheme -eq 'Light') { '#92400E' } else { '#FDE68A' })
                                    ))
                                    $item.IsChecked = $true
                                } elseif ($ivCmp -eq $svvCmp) {
                                    Set-StatusBadge $item (T 'BadgeUpToDate') '#14532D' '#86EFAC'
                                    $item.RowFg = Get-PrimaryFgBrush
                                    $item.IsChecked = $false
                                } else {
                                    # Yüklü versiyon Store'dakinden büyük (insider/dev?)
                                    Set-StatusBadge $item (T 'BadgeAhead') '#1E3A5F' '#93C5FD'
                                    $item.RowFg = Get-PrimaryFgBrush
                                    $item.IsChecked = $false
                                }
                            } elseif ($iv -lt $svv) {
                                Set-StatusBadge $item (T 'BadgeUpdateAvailable') '#2D2612' '#FDE68A'
                                $item.RowFg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString(
                                    $(if ($script:CurrentTheme -eq 'Light') { '#92400E' } else { '#FDE68A' })
                                ))
                                $item.IsChecked = $true
                            } else {
                                Set-StatusBadge $item (T 'BadgeUpToDate') '#14532D' '#86EFAC'
                                $item.RowFg = Get-PrimaryFgBrush
                                $item.IsChecked = $false
                            }
                        } catch {
                            Set-StatusBadge $item (T 'BadgeUnknown') '#27272A' '#A1A1AA'
                            $item.IsChecked = $false
                        }
                    }
                }
            }

            # İlerleme mesajı
            $done = ($script:InstalledApps | Where-Object { $_.SizeText -ne '...' }).Count
            $total = $script:instStoreTotal
            if ($lblInstFetchStatus) {
                $lblInstFetchStatus.Text = ((T 'StatusFetching') -f $done, $total)
            }

            # Tüm runspace'ler bitti mi?
            if ($script:instStoreRunspaces.Count -eq 0) {
                $script:instStoreTimer.Stop()
                try { $script:instStorePool.Close(); $script:instStorePool.Dispose() } catch {}

                $updateCount = @($script:InstalledApps | Where-Object { $_.Status -eq (T 'BadgeUpdateAvailable') }).Count
                $naCount     = @($script:InstalledApps | Where-Object { $_.Status -eq (T 'BadgeNA') }).Count
                $okCount     = @($script:InstalledApps | Where-Object { $_.Status -eq (T 'BadgeUpToDate') }).Count

                if ($lblInstalledCount) {
                    $lblInstalledCount.Text = ((T 'StatusAppsFound') -f $script:InstalledApps.Count) + '  |  ' + ((T 'StatusUpdatesAvail') -f $updateCount)
                }
                if ($lblInstFetchStatus) {
                    $lblInstFetchStatus.Text = ((T 'StatusDoneSummary') -f $okCount, $updateCount, $naCount)
                }
                Update-InstalledActionButtons
                Set-Status ((T 'StatusCheckComplete') -f $updateCount)
            }
        })
        $script:instStoreTimer.Start()

    } catch {
        Set-Status "Error: $($_.Exception.Message)"
        if ($lblInstalledCount) { $lblInstalledCount.Text = "Error scanning apps" }
    }
}

function Load-DownloadedFiles {
    $script:DlFiles = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    if ($dlCards) { $dlCards.ItemsSource = $script:DlFiles }

    # Downloads sekmesi hem $script:DownloadFolder hem de Desktop\StoreDownload'ı tarar
    $dlSearchRoots = @()
    if (-not [string]::IsNullOrWhiteSpace($script:DownloadFolder) -and (Test-Path $script:DownloadFolder)) {
        $dlSearchRoots += $script:DownloadFolder
    }
    $desktopDl = Join-Path ([Environment]::GetFolderPath('Desktop')) 'StoreDownload'
    if ((Test-Path $desktopDl) -and $desktopDl -ne $script:DownloadFolder) {
        $dlSearchRoots += $desktopDl
    }
    $dlRoot = if ($dlSearchRoots.Count -gt 0) { $dlSearchRoots[0] } else { $script:DownloadFolder }
    if ($dlSearchRoots.Count -eq 0) {
        if ($lblDlPercent) { $lblDlPercent.Text = '0%' }
        if ($lblDlQueued)  { $lblDlQueued.Text  = '0 / 0' }
        if ($txtLog)       { $txtLog.Text = ((T 'DlFolderNotFound') -f $dlRoot) }
        return
    }

    $files = @($dlSearchRoots | ForEach-Object {
        Get-ChildItem $_ -Recurse -File -Include *.appx,*.appxbundle,*.msix,*.msixbundle,*.exe,*.msi -ErrorAction SilentlyContinue
    }) | Sort-Object LastWriteTime -Descending

    $totalSize = 0L
    foreach ($f in $files) {
        $item = New-Object PackageItem
        $item.FileName  = $f.Name
        $item.SizeText  = Format-Size $f.Length
        $item.SizeBytes = 100L  # progress 100% (already downloaded)
        $item.Url       = $f.FullName
        $item.Version   = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
        Set-StatusBadge $item 'Complete' '#14532D' '#86EFAC'
        $item.RowFg = Get-PrimaryFgBrush
        $script:DlFiles.Add($item)
        $totalSize += $f.Length
    }

    if ($lblDlQueued)  { $lblDlQueued.Text  = "0 / $($files.Count)" }
    if ($progDownload) { $progDownload.Value = if ($files.Count -gt 0) { 100 } else { 0 } }
    if ($lblDlPercent) { $lblDlPercent.Text  = if ($files.Count -gt 0) { '100%' } else { '0%' } }
    if ($lblDlSpeed)   { $lblDlSpeed.Text    = Format-Size $totalSize }
    if ($lblDlEta)     { $lblDlEta.Text      = "$($files.Count) file(s)" }

    # Log
    if ($txtLog) {
        $rootsList = $dlSearchRoots -join ', '
        $logLines = @("$($script:Strings[$script:Lang].PageDownloads): $rootsList", "Total: $($files.Count) file(s), $(Format-Size $totalSize)", "")
        foreach ($f in ($files | Select-Object -First 20)) {
            $logLines += "$($f.LastWriteTime.ToString('HH:mm:ss'))  [OK]  $($f.Name)  ($(Format-Size $f.Length))"
        }
        if ($files.Count -gt 20) { $logLines += "... and $($files.Count - 20) more" }
        $txtLog.Text = $logLines -join "`n"
    }
}

function Load-History {
    $lvHistory.ItemsSource = $script:History
}

function Add-HistoryEntry([string]$pkg, [string]$size, [string]$result, [string]$bgHex, [string]$fgHex) {
    $item = New-Object PackageItem
    $item.Version  = (Get-Date -Format 'HH:mm:ss')
    $item.FileName = $pkg
    $item.SizeText = $size
    $item.RowFg    = Get-PrimaryFgBrush
    Set-StatusBadge $item $result $bgHex $fgHex
    $script:History.Insert(0, $item)
}

# Settings handlers
if ($btnRescan) {
    $btnRescan.Add_Click({ Load-InstalledApps })
}

if ($chkShowSystemApps) {
    $chkShowSystemApps.Add_Click({
        # Toggle edilince listeyi yeniden yükle
        Load-InstalledApps
    })
}
if ($chkInstalledAll) {
    $chkInstalledAll.Add_Click({
        $v = [bool]$chkInstalledAll.IsChecked
        foreach ($i in $script:InstalledApps) { $i.IsChecked = $v }
    })
}
if ($txtInstalledSearch) {
    $txtInstalledSearch.Add_TextChanged({
        $q = $txtInstalledSearch.Text.Trim().ToLower()
        if ([string]::IsNullOrEmpty($q)) {
            $lvInstalled.ItemsSource = $script:InstalledApps
        } else {
            $filtered = $script:InstalledApps | Where-Object { $_.FileName.ToLower().Contains($q) }
            $lvInstalled.ItemsSource = $filtered
        }
    })
}
if ($btnUpdateSelected) {
    $btnUpdateSelected.Add_Click({
        $sel = @($script:InstalledApps | Where-Object { $_.IsChecked })
        if ($sel.Count -eq 0) {
            Show-DarkDialog -Title (T 'NoSelectionTitle') -Icon Info -Buttons OK `
                -Message ((T 'NoSelectionMsg') -f (T 'BadgeUpdateAvailable')) | Out-Null
            return
        }

        # Kullanıcıya kuyruğu açıkla
        $names = @($sel | ForEach-Object { ((T 'UpdateQueueDetail') -f $_.FileName, $_.Version, $_.SizeText) }) -join "`n"
        $queueMsg = ((T 'UpdateQueueConfirmMsg') -f $sel.Count) + "`n`n" + (T 'UpdateQueueConfirmSub') + "`n" + (T 'StatusScanning' | ForEach-Object { "" })
        $res   = Show-DarkDialog -Title (T 'UpdateQueueTitle2') -Icon Question -Buttons OKCancel `
                  -Message (((T 'UpdateQueueConfirmMsg') -f $sel.Count) + "`n`n" + (T 'UpdateQueueConfirmSub')) `
                  -Details $names
        if ($res -ne 'OK') { return }

        # Kuyruğa al
        $script:UpdateQueue = [System.Collections.Queue]::new()
        foreach ($a in $sel) {
            $script:UpdateQueue.Enqueue([PSCustomObject]@{
                PackageFamilyName = $a.Url
                AppName           = $a.FileName
                InstalledVersion  = $a.Version
                StoreVersion      = $a.SizeText
            })
        }
        $script:UpdateQueueTotal = $sel.Count
        $script:UpdateQueueDone  = 0

        # Fetch sekmesine geç
        $NavList.SelectedIndex = 0
        Start-NextUpdateInQueue
    })
}

# ── Update kuyruğundan sonraki app'i işle ──────────────────────────
function Start-NextUpdateInQueue {
    if (-not $script:UpdateQueue -or $script:UpdateQueue.Count -eq 0) {
        # Kuyruk bitti
        if ($script:UpdateQueueTotal -gt 0) {
            Set-Status ((T 'StatusUpdateQueueDone') -f $script:UpdateQueueDone, $script:UpdateQueueTotal)
            # lblInstFetchStatus'taki kuyruk durumunu temizle
            if ($lblInstFetchStatus) { $lblInstFetchStatus.Text = '' }
            Show-DarkDialog -Title (T 'UpdateQueueTitle') -Icon Success -Buttons OK `
                -Message (T 'StatusUpdateQueueFinished') `
                -Details ((T 'StatusUpdateQueueProcessed') -f $script:UpdateQueueDone, $script:UpdateQueueTotal) | Out-Null
        }
        $script:UpdateQueueTotal = 0
        $script:UpdateQueueDone  = 0
        return
    }

    $next = $script:UpdateQueue.Dequeue()
    $script:UpdateQueueDone++

    # Ana durum çubuğuna ve Yüklü Uygulamalar fetch status'una yaz
    $msg = (T 'StatusUpdateQueue') -f $script:UpdateQueueDone, $script:UpdateQueueTotal, $next.AppName
    Set-Status $msg
    if ($lblInstFetchStatus) { $lblInstFetchStatus.Text = $msg }

    # cmbPackage'a PFN yaz, fetch'i tetikle
    $cmbPackage.Text = $next.PackageFamilyName
    $txtUrl.Text     = ''

    # Otomatik fetch
    if ($btnFetch.IsEnabled) {
        $btnFetch.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    }

    # Fetch tamamlanınca otomatik Download All -> Install Apps
    # Flag ile sonraki adımı chain'liyoruz
    $script:AutoDownloadAfterFetch = $true
    $script:AutoInstallAfterDownload = $true
}

# ─── Uninstall single app by PackageFamilyName ─────────────────────
# Referans script'teki 3 kademeli mantık:
#   1) Remove-AppxPackage -AllUsers    (admin gerekir; tüm kullanıcılardan siler)
#   2) Remove-AppxPackage (current user fallback)
#   3) Remove-AppxProvisionedPackage   (yeni kullanıcılar için geri yüklenmesin)
function Uninstall-StoreApp {
    param(
        [Parameter(Mandatory=$true)][string]$PackageFamilyName,
        [Parameter(Mandatory=$true)][string]$AppName
    )
    $r = [PSCustomObject]@{
        Success       = $false
        RemovedAny    = $false
        StillInstalled= $false
        Errors        = New-Object System.Collections.ArrayList
        Message       = ''
    }

    # 1) AllUsers kaldırma (primary)
    try {
        $pkgs = @(Get-AppxPackage -AllUsers -PackageTypeFilter Main -ErrorAction SilentlyContinue |
                  Where-Object { $_.PackageFamilyName -eq $PackageFamilyName })
        foreach ($pkg in $pkgs) {
            try {
                Remove-AppxPackage -Package $pkg.PackageFullName -AllUsers -ErrorAction Stop
                $r.RemovedAny = $true
            } catch {
                # 2) Current user fallback
                try {
                    Remove-AppxPackage -Package $pkg.PackageFullName -ErrorAction Stop
                    $r.RemovedAny = $true
                } catch {
                    [void]$r.Errors.Add($_.Exception.Message)
                }
            }
        }
    } catch {
        [void]$r.Errors.Add($_.Exception.Message)
    }

    # 3) Provisioned paket kaldırma (yeni kullanıcılar için reprovisioning'i önle)
    try {
        $pfnBase = ($PackageFamilyName -split '_')[0]
        $prov = @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue |
                  Where-Object { $_.PackageName -and (($_.PackageName -split '_')[0] -eq $pfnBase) })
        foreach ($pp in $prov) {
            try {
                Remove-AppxProvisionedPackage -Online -PackageName $pp.PackageName -ErrorAction Stop | Out-Null
                $r.RemovedAny = $true
            } catch {
                [void]$r.Errors.Add($_.Exception.Message)
            }
        }
    } catch {}

    # Son kontrol - hâlâ kurulu mu?
    try {
        $check = @(Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue |
                   Where-Object { $_.PackageFamilyName -eq $PackageFamilyName })
        if ($check.Count -gt 0) { $r.StillInstalled = $true }
    } catch {}

    if (-not $r.StillInstalled) {
        $r.Success = $true
        $r.Message = "Uninstalled: $AppName"
    } else {
        $errTxt = if ($r.Errors.Count -gt 0) { $r.Errors[0] } else { "System-protected or access denied" }
        if ($errTxt.Length -gt 100) { $errTxt = $errTxt.Substring(0,100) + "..." }
        $r.Message = "Failed: $errTxt"
    }
    return $r
}

# ─── Context menu: Uninstall (sağ tık tek app) ─────────────────────
if ($ctxInstUninstall) {
    $ctxInstUninstall.Add_Click({
        $target = $lvInstalled.SelectedItem
        if (-not $target) { return }

        $appName = $target.FileName
        $pfn     = $target.Url
        if ([string]::IsNullOrWhiteSpace($pfn)) {
            Set-Status "No PackageFamilyName for this item."
            return
        }

        $res = Show-DarkDialog -Title (T 'UninstallTitle') -Icon Warning -Buttons YesNo `
                -Message ((T 'UninstallMsg') -f $appName) `
                -Details ((T 'UninstallPFN') -f $pfn)
        if ($res -ne 'Yes') { return }

        Set-Status "Uninstalling: $appName..."
        Set-StatusBadge $target 'UNINSTALLING' '#2A2419' '#FDE68A'

        $result = Uninstall-StoreApp -PackageFamilyName $pfn -AppName $appName

        if ($result.Success) {
            # Listeden çıkar
            try { [void]$script:InstalledApps.Remove($target) } catch {}
            if ($lblInstalledCount) {
                $lblInstalledCount.Text = ((T 'StatusAppsFound') -f $script:InstalledApps.Count)
            }
            Set-Status $result.Message
            Add-HistoryEntry $appName '-' 'Uninstalled' '#450A0A' '#FCA5A5'
        } else {
            Set-StatusBadge $target 'UNINSTALL FAILED' '#450A0A' '#FCA5A5'
            Set-Status $result.Message
        }
    })
}

# ─── Uninstall Selected (batch) ─────────────────────────────────────
if ($btnUninstallSelected) {
    $btnUninstallSelected.Add_Click({
        $sel = @($script:InstalledApps | Where-Object { $_.IsChecked })
        if ($sel.Count -eq 0) {
            Show-DarkDialog -Title (T 'NoSelectionTitle') -Icon Info -Buttons OK `
                -Message (T 'NoSelectionUninstall') | Out-Null
            return
        }

        # Admin check
        $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
            [Security.Principal.WindowsBuiltInRole]::Administrator)
        if (-not $isAdmin) {
            $warnRes = Show-DarkDialog -Title (T 'AdminTitle') -Icon Warning -Buttons YesNo `
                -Message (T 'AdminMsgUpdate') `
                -Details (T 'AdminContinue')
            if ($warnRes -ne 'Yes') { return }
        }

        # Onay
        $names = @($sel | ForEach-Object { " - $($_.FileName)" }) -join "`n"
        $res   = Show-DarkDialog -Title (T 'UninstallSelectedTitle') -Icon Warning -Buttons YesNo `
                  -Message ((T 'UninstallSelectedMsg') -f $sel.Count) `
                  -Details $names
        if ($res -ne 'Yes') { return }

        $btnUninstallSelected.IsEnabled = $false
        $btnUpdateSelected.IsEnabled    = $false
        $btnRescan.IsEnabled            = $false

        $total      = $sel.Count
        $successCnt = 0
        $failCnt    = 0
        $current    = 0
        $toRemove   = New-Object System.Collections.ArrayList

        foreach ($item in $sel) {
            $current++
            $appName = $item.FileName
            $pfn     = $item.Url
            Set-Status ("$(T 'BtnUninstallSelected') {0}/{1}: {2}..." -f $current, $total, $appName)
            Set-StatusBadge $item 'UNINSTALLING' '#2A2419' '#FDE68A'
            # UI'ın refresh olmasına izin ver
            $window.Dispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::Render)

            if ([string]::IsNullOrWhiteSpace($pfn)) {
                Set-StatusBadge $item 'NO PFN' '#450A0A' '#FCA5A5'
                $failCnt++
                continue
            }

            $result = Uninstall-StoreApp -PackageFamilyName $pfn -AppName $appName

            if ($result.Success) {
                $successCnt++
                [void]$toRemove.Add($item)
                Add-HistoryEntry $appName '-' 'Uninstalled' '#450A0A' '#FCA5A5'
            } else {
                Set-StatusBadge $item 'UNINSTALL FAILED' '#450A0A' '#FCA5A5'
                $failCnt++
            }
        }

        # Başarılı kaldırılanları listeden düşür
        foreach ($it in $toRemove) {
            try { [void]$script:InstalledApps.Remove($it) } catch {}
        }
        if ($lblInstalledCount) {
            $lblInstalledCount.Text = ((T 'StatusAppsFound') -f $script:InstalledApps.Count)
        }

        $btnUninstallSelected.IsEnabled = $true
        $btnUpdateSelected.IsEnabled    = $true
        $btnRescan.IsEnabled            = $true
        Set-Status (((T 'UninstallResultMsg') + " {0}/{1}") -f $successCnt, ($successCnt + $failCnt))

        $iconType = if ($failCnt -gt 0) { 'Warning' } else { 'Success' }
        Show-DarkDialog -Title (T 'UninstallResultTitle') -Icon $iconType -Buttons OK `
            -Message (T 'UninstallResultMsg') `
            -Details (((T 'UninstallSuccess') -f $successCnt) + "`n" + ((T 'UninstallFailed') -f $failCnt)) | Out-Null
    })
}

# ─── Context menu: Copy helpers ─────────────────────────────────────
if ($ctxInstCopyPfn) {
    $ctxInstCopyPfn.Add_Click({
        $target = $lvInstalled.SelectedItem
        if ($target -and $target.Url) {
            [System.Windows.Clipboard]::SetText($target.Url)
            Set-Status "Copied PFN: $($target.Url)"
        }
    })
}
if ($ctxInstCopyName) {
    $ctxInstCopyName.Add_Click({
        $target = $lvInstalled.SelectedItem
        if ($target -and $target.FileName) {
            [System.Windows.Clipboard]::SetText($target.FileName)
            Set-Status "Copied name: $($target.FileName)"
        }
    })
}
if ($ctxInstCopyVer) {
    $ctxInstCopyVer.Add_Click({
        $target = $lvInstalled.SelectedItem
        if ($target -and $target.Version) {
            [System.Windows.Clipboard]::SetText($target.Version)
            Set-Status "Copied version: $($target.Version)"
        }
    })
}
if ($ctxInstOpenStore) {
    $ctxInstOpenStore.Add_Click({
        $target = $lvInstalled.SelectedItem
        if ($target -and $target.Url) {
            $storeUrl = "ms-windows-store://pdp/?PFN=$($target.Url)"
            try { Start-Process $storeUrl } catch { Set-Status "Could not open Store: $($_.Exception.Message)" }
        }
    })
}

if ($ctxInstOpenFolder) {
    $ctxInstOpenFolder.Add_Click({
        $target = $lvInstalled.SelectedItem
        if ($target -and $target.FileName) {
            try {
                # Get-AppxPackage ile InstallLocation'ı bul
                $pkg = Get-AppxPackage -AllUsers | Where-Object { $_.Name -eq $target.FileName } | Select-Object -First 1
                if (-not $pkg) { $pkg = Get-AppxPackage | Where-Object { $_.Name -eq $target.FileName } | Select-Object -First 1 }
                if ($pkg -and $pkg.InstallLocation -and (Test-Path $pkg.InstallLocation)) {
                    Start-Process explorer.exe $pkg.InstallLocation
                } else {
                    Set-Status "Install folder not found for: $($target.FileName)"
                }
            } catch {
                Set-Status "Error: $($_.Exception.Message)"
            }
        }
    })
}

if ($btnApplySettings) {
    $btnApplySettings.Add_Click({
        # Dil
        if ($cmbSettingsLang) {
            $script:Lang = if ($cmbSettingsLang.SelectedIndex -eq 0) { 'EN' } else { 'TR' }
        }
        # Tema
        if ($cmbSettingsTheme) {
            $themeName = if ($cmbSettingsTheme.SelectedIndex -eq 0) { 'Dark' } else { 'Light' }
            Apply-Theme -ThemeName $themeName
        }
        # Arch varsayılanını güncelle
        if ($cmbSettingsArch -and $cmbSettingsArch.SelectedItem) {
            $script:AppSettings.DefaultArch = $cmbSettingsArch.SelectedItem.Content
            if ($cmbArch) { $cmbArch.SelectedIndex = $cmbSettingsArch.SelectedIndex }
        }
        # Ring varsayılanını güncelle
        if ($cmbSettingsRing -and $cmbSettingsRing.SelectedItem) {
            $script:AppSettings.DefaultRing = $cmbSettingsRing.SelectedItem.Content.ToString()
            if ($cmbRing) { $cmbRing.SelectedIndex = $cmbSettingsRing.SelectedIndex }
            if ($cmbInstalledRing) { $cmbInstalledRing.SelectedIndex = $cmbSettingsRing.SelectedIndex }
        }
        # Dili uygula
        Apply-Language
        # Kaydet
        Save-AppSettings
        Set-Status (if ($script:Lang -eq 'TR') { 'Ayarlar uygulandı.' } else { 'Settings applied.' })
    })
}

if ($btnChangeDlFolder) {
    $btnChangeDlFolder.Add_Click({
        $fd = New-Object System.Windows.Forms.FolderBrowserDialog
        $fd.SelectedPath = $script:DownloadFolder
        if ($fd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $script:DownloadFolder = $fd.SelectedPath
            if ($lblDlFolder) { $lblDlFolder.Text = $script:DownloadFolder }
            Save-AppSettings
        }
    })
}
if ($cmbSettingsLang) {
    $cmbSettingsLang.Add_SelectionChanged({
        $script:Lang = if ($cmbSettingsLang.SelectedIndex -eq 0) { 'EN' } else { 'TR' }
        Apply-Language
        Save-AppSettings
    })
}
$NavList.Add_SelectionChanged({
    Apply-PageHeader
    # Sekme içeriklerini göster/gizle
    $idx = $NavList.SelectedIndex
    $lvPackages.Visibility  = if ($idx -eq 0) { 'Visible' } else { 'Collapsed' }
    $lvInstalled.Visibility = if ($idx -eq 1) { 'Visible' } else { 'Collapsed' }
    $pnlDownloads.Visibility= if ($idx -eq 2) { 'Visible' } else { 'Collapsed' }
    $pnlSettings.Visibility = if ($idx -eq 3) { 'Visible' } else { 'Collapsed' }
    $lvHistory.Visibility   = if ($idx -eq 4) { 'Visible' } else { 'Collapsed' }
    # Sekmeye özel toolbar görünürlüğü
    $fetchToolbar.Visibility     = if ($idx -eq 0) { 'Visible' } else { 'Collapsed' }
    $installedToolbar.Visibility = if ($idx -eq 1) { 'Visible' } else { 'Collapsed' }
    $inputCard.Visibility        = if ($idx -eq 0) { 'Visible' } else { 'Collapsed' }
    # Installed Apps sekmesine girilince listeyi doldur
    if ($idx -eq 1 -and $lvInstalled.Items.Count -eq 0) { Load-InstalledApps }
    # Downloads sekmesine girilince klasörü tara
    if ($idx -eq 2) { Load-DownloadedFiles }
    # Settings sekmesine girilince bilgileri güncelle
    if ($idx -eq 3) {
        $lblDlFolder.Text = $script:DownloadFolder
        $lblRuntime.Text = "PowerShell $($PSVersionTable.PSVersion)"
        if ($cmbSettingsLang)  { $cmbSettingsLang.SelectedIndex  = if ($script:Lang -eq 'EN') { 0 } else { 1 } }
        if ($cmbSettingsTheme) { $cmbSettingsTheme.SelectedIndex = if ($script:CurrentTheme -eq 'Dark') { 0 } else { 1 } }
        if ($cmbSettingsArch)  {
            $ai = @('x64','x86','ARM64','ARM').IndexOf($script:AppSettings.DefaultArch)
            if ($ai -ge 0) { $cmbSettingsArch.SelectedIndex = $ai }
        }
        if ($cmbSettingsRing)  {
            $ri = @('Retail','Preview','Fast','Slow').IndexOf($script:AppSettings.DefaultRing)
            if ($ri -ge 0) { $cmbSettingsRing.SelectedIndex = $ri }
        }
    }
    # History sekmesine girilince geçmişi göster
    if ($idx -eq 4) { Load-History }
})

$btnLang.Add_Click({
    $script:Lang = if ($script:Lang -eq 'EN') { 'TR' } else { 'EN' }
    Apply-Language
})

# ─── Theme palettes ─────────────────────────────────────────────────
$script:Themes = @{
    'Dark' = @{
        AccentBrush   = '#F59E0B'
        AccentHover   = '#D97706'
        AccentPress   = '#B45309'
        SurfaceBrush  = '#18181B'
        SidebarBrush  = '#09090B'
        CardBrush     = '#14141A'
        ListBrush     = '#0E0E13'
        TextPrimary   = '#F4F4F5'
        TextSecondary = '#A1A1AA'
        TextDisabled  = '#52525B'
        RowAlt        = '#11111A'
        BorderColor   = '#27272A'
        InputBg       = '#0E0E13'
        InputBorder   = '#3F3F46'
        HeaderBg      = '#0B0B0F'
        MenuBg        = '#18181B'
        MenuHover     = '#2A2A33'
        TitleBarBg    = '#0B0B0F'
        TitleBarFg    = '#D4D4D8'
    }
    'Light' = @{
        AccentBrush   = '#D97706'
        AccentHover   = '#B45309'
        AccentPress   = '#92400E'
        SurfaceBrush  = '#FFFFFF'
        SidebarBrush  = '#F4F4F5'
        CardBrush     = '#FAFAFA'
        ListBrush     = '#FFFFFF'
        TextPrimary   = '#18181B'
        TextSecondary = '#52525B'
        TextDisabled  = '#A1A1AA'
        RowAlt        = '#F4F4F5'
        BorderColor   = '#D4D4D8'
        InputBg       = '#FFFFFF'
        InputBorder   = '#D4D4D8'
        HeaderBg      = '#E4E4E7'
        MenuBg        = '#FFFFFF'
        MenuHover     = '#F4F4F5'
        TitleBarBg    = '#E4E4E7'
        TitleBarFg    = '#18181B'
    }
}
$script:CurrentTheme = 'Dark'

function Apply-Theme {
    param([string]$ThemeName)
    if (-not $script:Themes.ContainsKey($ThemeName)) { return }
    $palette = $script:Themes[$ThemeName]
    $script:CurrentTheme = $ThemeName

    # Window.Resources'taki SolidColorBrush'ları YENİ instance ile değiştir.
    # PowerShell ColorConverter.ConvertFromString'in dönüşünü PSObject olarak
    # sarıyor; SolidColorBrush ctor'a geçirmeden önce [Color]'a açıkça cast et.
    foreach ($key in $palette.Keys) {
        if ($key -in @('TitleBarBg','TitleBarFg')) { continue }
        try {
            $rawColor = [System.Windows.Media.ColorConverter]::ConvertFromString($palette[$key])
            $color    = [System.Windows.Media.Color]$rawColor
            $newBrush = [System.Windows.Media.SolidColorBrush]::new($color)
            $newBrush.Freeze()
            $window.Resources[$key] = $newBrush
        } catch {}
    }

    # Window background - light/dark için pencere kenarındaki rengi güncelle
    try {
        $rawColor = [System.Windows.Media.ColorConverter]::ConvertFromString($palette.SurfaceBrush)
        $color    = [System.Windows.Media.Color]$rawColor
        $bgBrush  = [System.Windows.Media.SolidColorBrush]::new($color)
        $bgBrush.Freeze()
        $window.Background = $bgBrush
    } catch {}

    # UI'ı yeniden çizmeye zorla
    try { $window.UpdateLayout() } catch {}

    # Mevcut paket listelerindeki RowFg renklerini güncelle
    $primaryFg = $palette.TextPrimary
    $secondaryFg = $palette.TextSecondary
    $updateRowFg = {
        param($collection)
        if (-not $collection) { return }
        foreach ($item in $collection) {
            try {
                $currentHex = $null
                try { $currentHex = $item.RowFg.Color.ToString() } catch {}
                # Primary renkleri güncelle
                if ($currentHex -match 'F4F4F5|18181B|FFFFFFFF|FF18181B|FFF4F4F5') {
                    $item.RowFg = Get-PrimaryFgBrush
                }
                # Sarı (UPDATE AVAILABLE) rengi tema'ya göre güncelle
                if ($currentHex -match 'FDE68A|FFFDE68A') {
                    $hex = if ($ThemeName -eq 'Light') { '#92400E' } else { '#FDE68A' }
                    $item.RowFg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex))
                }
            } catch {}
        }
    }
    & $updateRowFg $script:Packages
    & $updateRowFg $script:InstalledApps
    & $updateRowFg $script:History

    # Theme button'ında ay/güneş ikonu göster
    if ($btnTheme) {
        if ($ThemeName -eq 'Dark') {
            $btnTheme.Content = [char]0xE706   # Sun (light tema'ya geçiş için)
            $btnTheme.ToolTip = 'Switch to light theme'
        } else {
            $btnTheme.Content = [char]0xE708   # Moon (dark tema'ya geçiş için)
            $btnTheme.ToolTip = 'Switch to dark theme'
        }
    }
}

$btnTheme.Add_Click({
    $next = if ($script:CurrentTheme -eq 'Dark') { 'Light' } else { 'Dark' }
    Apply-Theme -ThemeName $next
    Save-AppSettings
})

# ─── Sistem teması algılama (Windows AppsUseLightTheme registry değeri) ──
function Get-SystemTheme {
    try {
        $key = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize'
        $v = (Get-ItemProperty -Path $key -Name 'AppsUseLightTheme' -ErrorAction Stop).AppsUseLightTheme
        if ($v -eq 1) { return 'Light' } else { return 'Dark' }
    } catch {
        return 'Dark'  # default
    }
}

$btnFetch.Add_Click({
    # cmbPackage veya txtUrl'den input al
    $rawInput = $cmbPackage.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($rawInput)) { $rawInput = $txtUrl.Text.Trim() }
    if ([string]::IsNullOrWhiteSpace($rawInput)) {
        Set-Status ($script:Strings[$script:Lang].StatusNoUrl)
        return
    }

    # PackageList'ten Family URL'sini çözümle
    $resolvedUrl = $rawInput
    $matchedPkg = $PackageList | Where-Object { $_.Identity.Trim() -eq $rawInput } | Select-Object -First 1
    if ($matchedPkg) { $resolvedUrl = $matchedPkg.Family.Trim() }

    Set-Status ($script:Strings[$script:Lang].StatusFetch)
    $progMain.IsIndeterminate = $true

    # Orijinal scripteki Get-StorePackages / Get-PackageManifestInfo
    # fonksiyonlarını burada çağırabilirsin. Örnek:
    if ($UseOriginalBusinessLogic -and (Get-Command Get-StorePackages -ErrorAction SilentlyContinue)) {
        try {
            $arch = ($cmbArch.SelectedItem.Content)
            $ring = ($cmbRing.SelectedItem.Content)
            $results = Get-StorePackages -Url $resolvedUrl -Arch $arch -Ring $ring
            $script:Packages.Clear()
            foreach ($r in $results) {
                $item = New-Object PackageItem
                $item.FileName = $r.FileName
                $item.Version  = $r.Version
                $item.SizeBytes= [long]$r.Size
                $item.SizeText = Format-Size $item.SizeBytes
                $item.Url      = $r.Url
                $item.StoreId  = $r.StoreId
                Set-StatusBadge $item 'Ready' '#1F2A19' '#A7F3A0'
                $script:Packages.Add($item)
            }
            Set-Status ("Fetched {0} package(s)" -f $script:Packages.Count)
        } catch {
            Set-Status "Error: $($_.Exception.Message)"
        }
    } else {
        # Gerçek Store fetch
        $script:Packages.Clear()
        $arch = if ($cmbArch.SelectedItem) { $cmbArch.SelectedItem.Content } else { 'x64' }
        $ring = if ($cmbRing.SelectedItem) {
            switch ($cmbRing.SelectedItem.Content) { 'Retail'{'Retail'}; 'Preview'{'RP'}; 'Fast'{'WIF'}; 'Slow'{'WIS'}; default{'Retail'} }
        } else { 'Retail' }

        $script:fetchJob = Start-Job -ScriptBlock {
            param($fetchUrl, $arch, $ring)
            Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12

            # ── rg-adguard POST helper ────────────────────────────────────
            function Invoke-RgAdguard {
                param([string]$FetchUrl, [string]$Type, [string]$Ring)
                $enc  = [System.Web.HttpUtility]::UrlEncode($FetchUrl)
                $body = "type=$Type&url=$enc&ring=$Ring&lang=en-US"
                $bb   = [System.Text.Encoding]::UTF8.GetBytes($body)

                $req = [System.Net.HttpWebRequest]::Create('https://store.rg-adguard.net/api/GetFiles')
                $req.Method        = 'POST'
                $req.ContentType   = 'application/x-www-form-urlencoded'
                $req.ContentLength = $bb.Length
                $req.UserAgent     = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36'
                $req.Referer       = 'https://store.rg-adguard.net/'
                $req.Accept        = 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8'
                $req.Headers.Add('Accept-Language', 'en-US,en;q=0.5')
                $req.Timeout       = 60000

                $rs = $req.GetRequestStream(); $rs.Write($bb,0,$bb.Length); $rs.Close()
                $resp = $req.GetResponse()
                $rdr  = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
                $h    = $rdr.ReadToEnd(); $rdr.Close(); $resp.Close()
                return $h
            }

            # Envelope - UI thread'de diagnostic için
            $envelope = [PSCustomObject]@{
                Items         = @()
                HtmlLen       = 0
                LinkCount     = 0
                RawLinkCount  = 0
                UsedType      = ''
                UsedRing      = ''
                Error         = $null
            }

            try {
                # ── İlk deneme: kullanıcının seçtiği ring ve uygun type ──
                $ftype   = if ($fetchUrl -match '^https?://') { 'url' } else { 'PackageFamilyName' }
                $ringVal = switch ($ring) { 'Retail'{'Retail'}; 'RP'{'RP'}; 'WIF'{'WIF'}; 'WIS'{'WIS'}; default{'Retail'} }

                $html = Invoke-RgAdguard -FetchUrl $fetchUrl -Type $ftype -Ring $ringVal
                $envelope.HtmlLen  = $html.Length
                $envelope.UsedType = $ftype
                $envelope.UsedRing = $ringVal

                $links = [regex]::Matches($html, '<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
                $envelope.RawLinkCount = $links.Count

                # ── Retry: eğer Retail değilse ve hiç link yoksa Retail dene ──
                if ($links.Count -eq 0 -and $ringVal -ne 'Retail') {
                    $html2 = Invoke-RgAdguard -FetchUrl $fetchUrl -Type $ftype -Ring 'Retail'
                    $links2 = [regex]::Matches($html2, '<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
                    if ($links2.Count -gt 0) {
                        $html  = $html2
                        $links = $links2
                        $envelope.UsedRing     = 'Retail (fallback)'
                        $envelope.HtmlLen      = $html.Length
                        $envelope.RawLinkCount = $links.Count
                    }
                }

                # ── HAM link toplama ──────────────────────────────────────
                $rawList = New-Object System.Collections.ArrayList

                foreach ($lk in $links) {
                    $fn  = $lk.Groups[2].Value -replace '<[^>]*>',''
                    try { $fn = [System.Web.HttpUtility]::HtmlDecode($fn.Trim()) } catch { $fn = $fn.Trim() }
                    $url = $lk.Groups[1].Value

                    # Geçersiz uzantıları filtrele
                    if ($fn -match 'BlockMap|\.eappx|\.emsix') { continue }
                    if ($fn -notmatch '\.(appx|appxbundle|msix|msixbundle|exe|msi)$') { continue }

                    $isInstaller = $fn -match '\.(exe|msi)$'
                    $parts       = $fn -split '_'
                    if (-not $isInstaller -and $parts.Count -lt 2) { continue }

                    $baseName = if ($parts.Count -ge 1 -and $parts[0]) { $parts[0] } else {
                        [System.IO.Path]::GetFileNameWithoutExtension($fn)
                    }

                    # Version çıkarımı (3 kademeli fallback)
                    $ver = [Version]'0.0.0.0'
                    if ($fn -match '_(\d+(?:\.\d+)+)_') { try { $ver = [Version]$Matches[1] } catch {} }
                    elseif ($parts.Count -ge 2)        { try { $ver = [Version]$parts[1] } catch {} }
                    elseif ($fn -match '(\d+(?:\.\d+){1,3})') { try { $ver = [Version]$Matches[1] } catch {} }

                    $isBundle = $fn -match '\.(appxbundle|msixbundle)$'
                    $isDep    = (-not $isInstaller) -and ($baseName -match 'VCLibs|NET\.Native|WinJS|UI\.Xaml|WinAppRuntime|WindowsAppRuntime')

                    # HEAD request ile boyut (opsiyonel)
                    $size = 0L
                    try {
                        $rq2 = [System.Net.HttpWebRequest]::Create($url)
                        $rq2.Method    = 'HEAD'
                        $rq2.Timeout   = 8000
                        $rq2.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
                        $rp2 = $rq2.GetResponse()
                        $size = $rp2.ContentLength
                        $rp2.Close()
                    } catch {}

                    [void]$rawList.Add([PSCustomObject]@{
                        FileName    = $fn
                        Url         = $url
                        Version     = $ver
                        BaseName    = $baseName
                        IsDep       = $isDep
                        IsBundle    = $isBundle
                        IsInstaller = $isInstaller
                        Size        = $size
                    })
                }

                $envelope.Items     = $rawList.ToArray()
                $envelope.LinkCount = $rawList.Count
            }
            catch {
                $envelope.Error = $_.Exception.Message
            }

            return $envelope
        } -ArgumentList $resolvedUrl, $arch, $ring

        $script:fetchTimer = New-Object System.Windows.Threading.DispatcherTimer
        $script:fetchTimer.Interval = [TimeSpan]::FromMilliseconds(400)
        $script:fetchTimer.Add_Tick({
            $j = $script:fetchJob
            if (-not $j) { $script:fetchTimer.Stop(); return }
            if ($j.State -eq 'Completed') {
                $script:fetchTimer.Stop()
                # Envelope al - PowerShell job'ları objeyi array içinde sarar
                $jobOutput = @(Receive-Job $j); Remove-Job $j; $script:fetchJob = $null
                $envelope  = $null
                if ($jobOutput.Count -gt 0) {
                    $envelope = $jobOutput[0]
                    # Bazen PSCustomObject, bazen Deserialized.PSCustomObject olur
                }
                $script:Packages.Clear()

                # Envelope yapısı kontrolü
                if (-not $envelope -or -not $envelope.PSObject.Properties['Items']) {
                    Set-Status "Fetch returned invalid envelope. Output type: $($jobOutput.GetType().Name)"
                    $progMain.IsIndeterminate = $false; $btnFetch.IsEnabled = $true; return
                }

                if ($envelope.Error) {
                    Set-Status "Fetch error: $($envelope.Error)"
                    $progMain.IsIndeterminate = $false; $btnFetch.IsEnabled = $true; return
                }

                $rawResults = @($envelope.Items)
                if ($rawResults.Count -eq 0) {
                    $diag = "No packages found. HTML=$($envelope.HtmlLen) bytes, raw links=$($envelope.RawLinkCount), type=$($envelope.UsedType), ring=$($envelope.UsedRing)"
                    if ($envelope.HtmlLen -eq 0) {
                        $diag = "rg-adguard returned empty response. Check URL/network."
                    } elseif ($envelope.RawLinkCount -eq 0) {
                        $diag = "rg-adguard found no packages for this URL/ring. Try different ring or verify URL."
                    }
                    Set-Status $diag
                    $progMain.IsIndeterminate = $false; $btnFetch.IsEnabled = $true; return
                }

                # Start-Job deserialization Version'u string'e düşürür - recover et.
                # Ayrıca bool field'ları normalize et.
                $results = @(
                    foreach ($ri in $rawResults) {
                        $v = [Version]'0.0.0.0'
                        try { $v = [Version]($ri.Version.ToString()) } catch {}
                        [PSCustomObject]@{
                            FileName    = [string]$ri.FileName
                            Url         = [string]$ri.Url
                            Version     = $v
                            BaseName    = [string]$ri.BaseName
                            IsDep       = [bool]$ri.IsDep
                            IsBundle    = [bool]$ri.IsBundle
                            IsInstaller = [bool]$ri.IsInstaller
                            Size        = [long]$ri.Size
                        }
                    }
                )

                # ── Referans scriptteki kategorizasyon mantığı ─────────────
                # Kullanıcının seçtiği mimariyi yeniden al
                $selArch = if ($cmbArch.SelectedItem) { $cmbArch.SelectedItem.Content.ToString() } else { 'x64' }
                # Arch regex - kelime-sınırlı: '_x64_', '_x64.appx' vb. eşleşir
                # Ama 'arm64' içindeki 'x64' eşleşmez.
                $archPattern = "_$([regex]::Escape($selArch))(?=[_.])"

                # baseName -> entries map'leri (Main vs Dependency)
                # Generic Dictionary kullanıyoruz - PowerShell'in hashtable auto-unwrap
                # davranışından kaçınmak için. Value tipi List[object].
                $mainCandidates = New-Object 'System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[object]]'
                $depCandidates  = New-Object 'System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[object]]'

                foreach ($r in $results) {
                    $bn = $r.BaseName
                    if ([string]::IsNullOrWhiteSpace($bn)) { continue }
                    if ($r.IsDep) {
                        if (-not $depCandidates.ContainsKey($bn)) {
                            $depCandidates[$bn] = New-Object 'System.Collections.Generic.List[object]'
                        }
                        $depCandidates[$bn].Add($r)
                    } else {
                        if (-not $mainCandidates.ContainsKey($bn)) {
                            $mainCandidates[$bn] = New-Object 'System.Collections.Generic.List[object]'
                        }
                        $mainCandidates[$bn].Add($r)
                    }
                }

                $allItems = New-Object 'System.Collections.Generic.List[object]'

                # ── MAIN paketler: her baseName için ayrı latest ───────────
                foreach ($bn in @($mainCandidates.Keys)) {
                    $entries = @($mainCandidates[$bn])

                    # Installer (.exe/.msi) ayrı tut - her zaman göster
                    $installerEntries = @($entries | Where-Object { $_.IsInstaller })
                    $pkgEntries       = @($entries | Where-Object { -not $_.IsInstaller })

                    # Kademeli arch filtresi: 1) exact arch  2) neutral  3) hepsi
                    $matchList = @($pkgEntries | Where-Object { $_.FileName -match $archPattern })
                    if ($matchList.Count -eq 0) {
                        $matchList = @($pkgEntries | Where-Object { $_.FileName -match '_neutral(?=[_.])' })
                    }
                    if ($matchList.Count -eq 0) {
                        $matchList = @($pkgEntries)
                    }

                    $archFiltered = @($matchList) + @($installerEntries)
                    if ($archFiltered.Count -eq 0) { continue }

                    # Bu grup için Latest hesapla
                    $latestEntry = $archFiltered | Sort-Object Version -Descending | Select-Object -First 1
                    $latestVer   = if ($latestEntry) { $latestEntry.Version } else { [Version]'0.0.0.0' }

                    foreach ($e in ($archFiltered | Sort-Object Version -Descending)) {
                        $cat = if ($e.Version -eq $latestVer) { 'latest' } else { 'old' }
                        $allItems.Add([PSCustomObject]@{ Entry=$e; Category=$cat })
                    }
                }

                # ── DEPENDENCY paketler: aynı kademeli arch filtre ─────────
                foreach ($bn in @($depCandidates.Keys)) {
                    $entries = @($depCandidates[$bn])

                    $matchList = @($entries | Where-Object { $_.FileName -match $archPattern })
                    if ($matchList.Count -eq 0) {
                        $matchList = @($entries | Where-Object { $_.FileName -match '_neutral(?=[_.])' })
                    }
                    if ($matchList.Count -eq 0) {
                        $matchList = @($entries)
                    }
                    if ($matchList.Count -eq 0) { continue }

                    $latestEntry = $matchList | Sort-Object Version -Descending | Select-Object -First 1
                    $latestVer   = if ($latestEntry) { $latestEntry.Version } else { [Version]'0.0.0.0' }

                    foreach ($e in ($matchList | Sort-Object Version -Descending)) {
                        $cat = if ($e.Version -eq $latestVer) { 'dep' } else { 'old' }
                        $allItems.Add([PSCustomObject]@{ Entry=$e; Category=$cat })
                    }
                }

                # ── Sıralama: Latest > Dep > Older, sonra isim ─────────────
                $catOrder = @{ 'latest'=0; 'dep'=1; 'old'=2 }
                $sorted = $allItems | Sort-Object `
                    @{E = { $catOrder[$_.Category] }}, `
                    @{E = { $_.Entry.FileName }}

                foreach ($it in $sorted) {
                    $r   = $it.Entry
                    $cat = $it.Category
                    $statusFg  = switch ($cat) { 'latest'{'#22C55E'}; 'dep'{'#64B4FF'}; default{'#71717A'} }
                    $statusBg  = switch ($cat) { 'latest'{'#14532D'}; 'dep'{'#1E3A5F'}; default{'#27272A'} }
                    $statusTxt = switch ($cat) { 'latest'{T 'BadgeLatest'}; 'dep'{T 'BadgeDep'}; default{T 'BadgeOlder'} }
                    $rowFgHex  = if ($cat -eq 'old') { '#71717A' } else { $null }

                    $item = New-Object PackageItem
                    $item.FileName  = $r.FileName
                    $item.Version   = $r.Version.ToString()
                    $item.SizeText  = if ($r.Size -gt 0) { Format-Size $r.Size } else { '-' }
                    $item.Url       = $r.Url
                    $item.SizeBytes = [long]$r.Size
                    $item.IsChecked = ($cat -ne 'old')
                    $item.RowFg     = if ($rowFgHex) { New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($rowFgHex)) } else { Get-PrimaryFgBrush }
                    Set-StatusBadge $item $statusTxt $statusBg $statusFg
                    $script:Packages.Add($item)
                }

                # Ring metnini kullanıcıya göstermek için UI'dan yeniden oku
                $selRingTxt = if ($cmbRing.SelectedItem) { $cmbRing.SelectedItem.Content.ToString() } else { 'Retail' }
                Set-Status ("$($script:Packages.Count) package(s) found [arch=$selArch, ring=$selRingTxt]")
                $progMain.IsIndeterminate = $false; $progMain.Value = 100
                $btnFetch.IsEnabled = $true; Update-ActionButtonsState

                # ── Update kuyruğu chain: otomatik Download All ──────
                if ($script:AutoDownloadAfterFetch -and $script:Packages.Count -gt 0) {
                    $script:AutoDownloadAfterFetch = $false
                    # Latest + Dep checkbox'ları zaten otomatik işaretli
                    $window.Dispatcher.BeginInvoke([Action]{
                        $btnDownload.RaiseEvent(
                            [System.Windows.RoutedEventArgs]::new(
                                [System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
                    }, [System.Windows.Threading.DispatcherPriority]::Background) | Out-Null
                } elseif ($script:AutoDownloadAfterFetch) {
                    # Fetch hiç paket bulamadı - kuyruktaki sonraki app'e geç
                    $script:AutoDownloadAfterFetch = $false
                    $script:AutoInstallAfterDownload = $false
                    if ($script:UpdateQueue -and $script:UpdateQueue.Count -gt 0) {
                        Start-Sleep -Milliseconds 500
                        Start-NextUpdateInQueue
                    }
                }
            } elseif ($j.State -eq 'Failed') {
                $script:fetchTimer.Stop()
                $err = $j.ChildJobs[0].JobStateInfo.Reason.Message
                Remove-Job $j; $script:fetchJob = $null
                Set-Status "Fetch error: $err"
                $progMain.IsIndeterminate = $false; $btnFetch.IsEnabled = $true
                # Update kuyruğu varsa sonraki app'e geç
                if ($script:AutoDownloadAfterFetch) {
                    $script:AutoDownloadAfterFetch = $false
                    $script:AutoInstallAfterDownload = $false
                    if ($script:UpdateQueue -and $script:UpdateQueue.Count -gt 0) {
                        Start-NextUpdateInQueue
                    }
                }
            }
        })
        $btnFetch.IsEnabled = $false
        $script:fetchTimer.Start()
        return
    }
})

$btnSelectAll.Add_Click({
    foreach ($p in $script:Packages) { $p.IsChecked = $true }
    Update-ActionButtonsState
})
$btnDeselectAll.Add_Click({
    foreach ($p in $script:Packages) { $p.IsChecked = $false }
    Update-ActionButtonsState
})
$btnDownloadAll.Add_Click({
    foreach ($p in $script:Packages) { $p.IsChecked = $true }
    Update-ActionButtonsState
    $btnDownload.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
})


$btnBrowse.Add_Click({
    $fd = New-Object System.Windows.Forms.OpenFileDialog
    $fd.Multiselect = $true
    $fd.Filter = "Package files|*.appx;*.appxbundle;*.msix;*.msixbundle|All files|*.*"
    if ($fd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        foreach ($f in $fd.FileNames) {
            $fi = Get-Item $f
            $item = New-Object PackageItem
            $item.FileName = $fi.Name
            $item.Version  = '-'
            $item.SizeBytes= $fi.Length
            $item.SizeText = Format-Size $fi.Length
            $item.Url      = $fi.FullName
            Set-StatusBadge $item 'Local' '#2A2419' '#FDE68A'
            $script:Packages.Add($item)
        }
        Update-ActionButtonsState
        Set-Status ("Added {0} local file(s)" -f $fd.FileNames.Count)
    }
})

$btnClear.Add_Click({
    $script:Packages.Clear()
    Update-ActionButtonsState
    $progMain.Value = 0
    Set-Status ($script:Strings[$script:Lang].StatusReady)
})

$btnReset.Add_Click({
    if ($btnReset.Content -eq (T 'BtnCancelDownload') -or $btnReset.Content -eq 'Cancel Download') {
        $script:cancelDownload = $true
        $btnReset.Content = (T 'BtnCancelling')
        $btnReset.IsEnabled = $false
        return
    }
    $txtUrl.Text = ''
    $cmbPackage.Text = ''
    $script:Packages.Clear()
    Update-ActionButtonsState
    $progMain.Value = 0
    $progMain.IsIndeterminate = $false
    $btnReset.Content = (T 'BtnReset')
    $btnReset.IsEnabled = $true
    $script:cancelDownload = $false
    Set-Status ($script:Strings[$script:Lang].StatusReady)
})

$script:_suppressHeader = $false
$chkAll.Add_Click({
    # _suppressHeader aktifse bu click Update-ActionButtonsState'den geldi; yoksay
    if ($script:_suppressHeader) { return }

    # IsThreeState=True oldugunda uc durum doner; indeterminate -> hepsini sec
    $script:_suppressHeader = $true
    try {
        if ($chkAll.IsChecked -eq $false) {
            foreach ($p in $script:Packages) { $p.IsChecked = $false }
        } else {
            $chkAll.IsChecked = $true
            foreach ($p in $script:Packages) { $p.IsChecked = $true }
        }
    } catch {}
    $script:_suppressHeader = $false
    Update-ActionButtonsState
})

# Context Menu
function Get-SelectedItem { return $lvPackages.SelectedItem }

$ctxCopyName.Add_Click({    $it = Get-SelectedItem; if ($it) { [Windows.Clipboard]::SetText($it.FileName) } })
$ctxCopyVersion.Add_Click({ $it = Get-SelectedItem; if ($it) { [Windows.Clipboard]::SetText($it.Version) } })
$ctxCopyUrl.Add_Click({     $it = Get-SelectedItem; if ($it -and $it.Url) { [Windows.Clipboard]::SetText($it.Url) } })
$ctxCopyStoreId.Add_Click({ $it = Get-SelectedItem; if ($it -and $it.StoreId) { [Windows.Clipboard]::SetText($it.StoreId) } })
$ctxToggle.Add_Click({      $it = Get-SelectedItem; if ($it) { $it.IsChecked = -not $it.IsChecked; Update-ActionButtonsState } })
$ctxOpenUrl.Add_Click({     $it = Get-SelectedItem; if ($it -and $it.Url) { Start-Process $it.Url } })
$ctxOpenStore.Add_Click({   $it = Get-SelectedItem; if ($it -and $it.StoreId) { Start-Process ("ms-windows-store://pdp/?ProductId={0}" -f $it.StoreId) } })
$ctxOpenFolder.Add_Click({
    $it = Get-SelectedItem
    if ($it) {
        $filePath = $null
        if ($script:dlPackagePath -and (Test-Path $script:dlPackagePath)) {
            $candidate = Join-Path $script:dlPackagePath $it.FileName
            if (Test-Path $candidate) { $filePath = $candidate }
        }
        if (-not $filePath -and $script:lastPackagePath -and (Test-Path $script:lastPackagePath)) {
            $candidate = Join-Path $script:lastPackagePath $it.FileName
            if (Test-Path $candidate) { $filePath = $candidate }
        }
        if ($filePath) {
            # Dosyayi Explorer'da sec ve vurgula
            Start-Process explorer.exe ("/select,`"$filePath`"")
        } elseif ($script:dlPackagePath -and (Test-Path $script:dlPackagePath)) {
            Start-Process explorer.exe $script:dlPackagePath
        } elseif ($script:lastPackagePath -and (Test-Path $script:lastPackagePath)) {
            Start-Process explorer.exe $script:lastPackagePath
        } else {
            if (Test-Path $script:DownloadFolder) { Start-Process explorer.exe $script:DownloadFolder }
        }
    }
})
$ctxSelectVer.Add_Click({   Show-DarkDialog -Title $window.Title -Icon Info -Buttons OK -Message 'Select Version dialog - plug in original logic.' | Out-Null })
$ctxFileInfo.Add_Click({
    $it = Get-SelectedItem
    if ($it) {
        $details = @"
Name:    $($it.FileName)
Version: $($it.Version)
Size:    $($it.SizeText)
URL:     $($it.Url)
StoreId: $($it.StoreId)
"@
        Show-DarkDialog -Title (T 'FileInfoTitle') -Icon Info -Buttons OK `
            -Message (T 'FileInfoMsg') -Details $details | Out-Null
    }
})

# Download / Install
$script:cancelDownload = $false
$script:dlJobs = [System.Collections.Concurrent.ConcurrentDictionary[string,object]]::new()

$btnDownload.Add_Click({
    $sel = @($script:Packages | Where-Object { $_.IsChecked })
    if ($sel.Count -eq 0) { Set-Status "No items selected."; return }

    # İndirme klasörü
    $dlRoot = Join-Path ([Environment]::GetFolderPath('Desktop')) 'StoreDownload'
    $rawInput = $cmbPackage.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($rawInput)) { $rawInput = $txtUrl.Text.Trim() }
    $folderName = ($rawInput -replace '[\\/:*?"<>|]','_').Trim('_')
    if ([string]::IsNullOrWhiteSpace($folderName)) { $folderName = "StorePackages_$(Get-Date -Format 'yyyyMMdd_HHmmss')" }
    $packagePath = Join-Path $dlRoot $folderName
    if (-not (Test-Path $packagePath)) { New-Item -ItemType Directory -Path $packagePath -Force | Out-Null }
    $script:lastPackagePath = $packagePath

    # ── TÜM state'i script-scope'a koy (DispatcherTimer closure sorununu önlemek için) ──
    $script:cancelDownload    = $false
    $script:dlPackagePath     = $packagePath
    $script:dlTotal           = $sel.Count
    $script:dlDone            = 0
    $script:dlSuccess         = 0
    # Shared progress dict - worker runspace'leri buraya yazar, UI timer okur
    $script:dlProgress        = [System.Collections.Concurrent.ConcurrentDictionary[string,object]]::new()
    # Hız örneklemesi için
    $script:dlLastSampleTime  = $null
    $script:dlLastSampleBytes = 0L

    # Log başlat
    if ($txtLog) {
        $ts = (Get-Date -Format 'HH:mm:ss')
        $txtLog.Text = "$ts  [INFO]  Starting download of $($sel.Count) package(s) -> $packagePath`n"
    }

    $btnDownload.IsEnabled  = $false
    $btnReset.Content       = (T 'BtnCancelDownload')
    $progMain.Value         = 0

    # Her paket için ayrı Runspace (max 4 paralel indirme)
    $script:dlPool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, [Math]::Min($script:dlTotal, 4))
    $script:dlPool.Open()
    $script:dlRunspaces = [System.Collections.ArrayList]::new()

    foreach ($item in $sel) {
        $fn   = $item.FileName
        $url  = $item.Url
        $dest = Join-Path $packagePath $fn

        if (Test-Path $dest) {
            $item.Status = 'EXISTS'
            $item.StatusBg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString('#14532D'))
            $item.StatusFg = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString('#86EFAC'))
            $script:dlDone++; $script:dlSuccess++
            continue
        }
        if ([string]::IsNullOrWhiteSpace($url)) {
            Set-StatusBadge $item 'No URL' '#450A0A' '#FCA5A5'
            $script:dlDone++; continue
        }

        Set-StatusBadge $item 'Queued' '#27272A' '#A1A1AA'

        # Not: Shared dict'e initial kayıt YAZMIYORUZ. Worker ilk byte'ı alınca yazacak.
        # Böylece RunspacePool kuyruğunda bekleyen paketler "Queued" olarak kalır.

        $ps = [System.Management.Automation.PowerShell]::Create()
        $ps.RunspacePool = $script:dlPool
        [void]$ps.AddScript({
            param($url, $dest, $fn, $progressDict, $cancelFlag)
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
            $result = @{ FileName=$fn; Success=$false; Error=''; SizeBytes=0L }
            try {
                $req = [System.Net.HttpWebRequest]::Create($url)
                $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
                $resp       = $req.GetResponse()
                $totalBytes = $resp.ContentLength  # -1 olabilir (chunked encoding)

                # İlk kayıt - "Connecting"/"Starting" durumunu atlat
                $progressDict[$fn] = [PSCustomObject]@{
                    BytesDone  = 0L
                    BytesTotal = $totalBytes
                    Percent    = 0
                    Started    = $true
                }

                $respStream = $resp.GetResponseStream()
                $fileStream = [System.IO.File]::Create($dest)
                $buffer     = New-Object byte[] 65536
                $dlBytes    = 0L
                $lastUpdate = [DateTime]::UtcNow
                $wasCancelled = $false
                while (($read = $respStream.Read($buffer,0,$buffer.Length)) -gt 0) {
                    # İptal kontrolü - her chunk'ta kontrol et
                    if ($cancelFlag.Value) {
                        $wasCancelled = $true
                        break
                    }
                    $fileStream.Write($buffer,0,$read); $dlBytes += $read

                    # Shared dict'e progress yaz - 150 ms'de bir (UI spam engelleme)
                    $now = [DateTime]::UtcNow
                    if (($now - $lastUpdate).TotalMilliseconds -ge 150) {
                        $pct = if ($totalBytes -gt 0) { [int]($dlBytes*100/$totalBytes) } else { 0 }
                        $progressDict[$fn] = [PSCustomObject]@{
                            BytesDone  = $dlBytes
                            BytesTotal = $totalBytes
                            Percent    = $pct
                            Started    = $true
                        }
                        $lastUpdate = $now
                    }
                }
                $fileStream.Close(); $respStream.Close(); $resp.Close()
                # İptal edildiyse yarım dosyayı sil
                if ($wasCancelled) {
                    if (Test-Path $dest) { Remove-Item $dest -Force -ErrorAction SilentlyContinue }
                    $result.Error = 'Cancelled'
                    return $result
                }

                # Final progress update
                $progressDict[$fn] = [PSCustomObject]@{
                    BytesDone  = $dlBytes
                    BytesTotal = $totalBytes
                    Percent    = 100
                    Started    = $true
                }

                $result.SizeBytes = $dlBytes
                $result.Success = $true
            } catch {
                $result.Error = $_.Exception.Message
                if (Test-Path $dest) { Remove-Item $dest -Force -ErrorAction SilentlyContinue }
            }
            return $result
        })
        [void]$ps.AddParameters(@{ url=$url; dest=$dest; fn=$fn; progressDict=$script:dlProgress; cancelFlag=([ref]$script:cancelDownload) })
        $handle = $ps.BeginInvoke()
        [void]$script:dlRunspaces.Add([PSCustomObject]@{ PS=$ps; Handle=$handle; Item=$item; FileName=$fn })
    }

    # ── Boyut formatlayıcı (timer içinde kullanmak için) ──
    $script:dlFormatBytes = {
        param([long]$b)
        if ($b -ge 1GB) { return "{0:N2} GB" -f ($b / 1GB) }
        if ($b -ge 1MB) { return "{0:N2} MB" -f ($b / 1MB) }
        if ($b -ge 1KB) { return "{0:N1} KB" -f ($b / 1KB) }
        return "$b B"
    }

    # Poll timer
    $script:dlTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:dlTimer.Interval = [TimeSpan]::FromMilliseconds(250)
    $script:dlTimer.Add_Tick({
        # ── Bitmiş runspace'leri topla ──
        $completed = @($script:dlRunspaces | Where-Object { $_.Handle.IsCompleted })
        foreach ($rs in $completed) {
            try {
                $res = $rs.PS.EndInvoke($rs.Handle)
                $rs.PS.Dispose()
                [void]$script:dlRunspaces.Remove($rs)
                $script:dlDone++
                $itm = $rs.Item
                if ($script:cancelDownload) {
                    Set-StatusBadge $itm 'Cancelled' '#27272A' '#A1A1AA'
                    # Yarım kalmış dosyayı sil
                    $partialDest = Join-Path $script:dlPackagePath $rs.FileName
                    if (Test-Path $partialDest) {
                        try { Remove-Item $partialDest -Force -ErrorAction SilentlyContinue } catch {}
                    }
                } elseif ($res.Success) {
                    $sz = if ($res.SizeBytes -gt 0) { Format-Size $res.SizeBytes } else { '-' }
                    $itm.SizeText = $sz
                    Set-StatusBadge $itm "DOWNLOADED" '#14532D' '#86EFAC'
                    $script:dlSuccess++
                    Add-HistoryEntry $res.FileName $sz 'Downloaded' '#14532D' '#86EFAC'
                    # Log güncelle
                    if ($txtLog) {
                        $ts = (Get-Date -Format 'HH:mm:ss')
                        $txtLog.Text = "$ts  [OK]  $($res.FileName)  ($sz)`n" + $txtLog.Text
                    }
                    # Tamamlanmış dosyayı progress dict'ten temizle
                    $null = $script:dlProgress.TryRemove($rs.FileName, [ref]$null)
                } else {
                    Set-StatusBadge $itm "FAILED" '#450A0A' '#FCA5A5'
                    $null = $script:dlProgress.TryRemove($rs.FileName, [ref]$null)
                }
            } catch {
                $script:dlDone++
                [void]$script:dlRunspaces.Remove($rs)
            }
        }

        # ── Aktif item'lar için progress göster + toplamları hesapla ──
        $aggDone  = 0L
        $aggTotal = 0L
        $activeCount = 0
        foreach ($rs in @($script:dlRunspaces)) {
            $fn = $rs.FileName
            $prog = $null
            if ($script:dlProgress.TryGetValue($fn, [ref]$prog) -and $prog) {
                $done = & $script:dlFormatBytes $prog.BytesDone
                if ($prog.BytesTotal -gt 0) {
                    # Boyut biliniyor: "74% - 208.18 MB/280.13 MB"
                    $tot = & $script:dlFormatBytes $prog.BytesTotal
                    Set-StatusBadge $rs.Item ("{0}% - {1}/{2}" -f $prog.Percent, $done, $tot) '#1E3A5F' '#93C5FD'
                    $aggDone  += [long]$prog.BytesDone
                    $aggTotal += [long]$prog.BytesTotal
                    $activeCount++
                } elseif ($prog.BytesDone -gt 0) {
                    # Chunked/boyut bilinmiyor ama indirmeye başladı: "45.2 MB downloaded"
                    Set-StatusBadge $rs.Item ("{0} downloaded" -f $done) '#1E3A5F' '#93C5FD'
                    $aggDone  += [long]$prog.BytesDone
                    $activeCount++
                } else {
                    # Started=true ama henüz byte yok (connecting/handshake)
                    Set-StatusBadge $rs.Item 'Starting...' '#1E3A5F' '#93C5FD'
                    $activeCount++
                }
            }
            # else: dict'te kayıt yok = henüz runspace pool'da kuyrukta, Queued kalır
        }

        # ── Hız hesabı (son örnekten beri geçen süre) ──
        $now = [DateTime]::UtcNow
        $speedTxt = ''
        if ($null -ne $script:dlLastSampleTime) {
            $elapsed = ($now - $script:dlLastSampleTime).TotalSeconds
            if ($elapsed -ge 0.4) {
                # Sadece hâlen indirmede olan byte'ları say (tamamlananlar dict'ten silindiği için otomatik)
                $diff = $aggDone - [long]$script:dlLastSampleBytes
                if ($diff -lt 0) { $diff = 0 }  # dosya tamamlanınca dict'ten silinmesi nedeniyle düşebilir
                $bps = $diff / $elapsed
                if ($bps -gt 0) {
                    $speedTxt = ' - ' + (& $script:dlFormatBytes ([long]$bps)) + '/s'
                }
                $script:dlLastSampleTime  = $now
                $script:dlLastSampleBytes = $aggDone
            }
        } else {
            $script:dlLastSampleTime  = $now
            $script:dlLastSampleBytes = $aggDone
        }

        # ── Genel progress bar: byte-bazlı (aktif dosyaların bileşik yüzdesi) ──
        # Bitmiş dosyalar %100 sayılır, aktifler mevcut yüzdeleriyle
        $finishedPct = if ($script:dlTotal -gt 0) { ($script:dlDone * 100.0 / $script:dlTotal) } else { 0 }
        $activePct   = 0.0
        if ($activeCount -gt 0 -and $aggTotal -gt 0) {
            $activePct = (($aggDone * 100.0 / $aggTotal) * $activeCount) / $script:dlTotal
        }
        $progMain.Value = [Math]::Min(100, [Math]::Round($finishedPct + $activePct))

        # ── Status bar: done/total, active, queued, toplam bytes, hız ──
        $activeActual = $script:dlRunspaces.Count  # pool'da olan (aktif + bekleyen)
        $queuedCount  = $activeActual - $activeCount
        if ($activeActual -gt 0 -and $aggTotal -gt 0) {
            $aggDoneTxt  = & $script:dlFormatBytes $aggDone
            $aggTotalTxt = & $script:dlFormatBytes $aggTotal
            $queuedTxt   = if ($queuedCount -gt 0) { ", queued: $queuedCount" } else { '' }
            Set-Status ("Downloading - done: {0}/{1}, active: {2}{3} - {4}/{5}{6}" -f `
                $script:dlDone, $script:dlTotal, $activeCount, $queuedTxt, $aggDoneTxt, $aggTotalTxt, $speedTxt)
        } elseif ($activeActual -gt 0) {
            $queuedTxt   = if ($queuedCount -gt 0) { ", queued: $queuedCount" } else { '' }
            Set-Status ("Downloading - done: {0}/{1}, active: {2}{3}" -f `
                $script:dlDone, $script:dlTotal, $activeCount, $queuedTxt)
        }

        # ── Tüm indirmeler bitti mi? ──
        if ($script:dlRunspaces.Count -eq 0) {
            $script:dlTimer.Stop()
            $script:dlLastSampleTime  = $null
            $script:dlLastSampleBytes = 0L
            try { $script:dlPool.Close(); $script:dlPool.Dispose() } catch {}
            $btnDownload.IsEnabled = $true
            $btnInstall.IsEnabled  = $true
            $btnReset.Content = (T 'BtnReset')
            $btnReset.IsEnabled = $true
            $progMain.Value = 100
            Set-Status ("{0}/{1} downloaded -> {2}" -f $script:dlSuccess, $script:dlTotal, $script:dlPackagePath)

            # ── Update kuyruğu chain: otomatik Install Apps ────────
            if ($script:AutoInstallAfterDownload -and $script:dlSuccess -gt 0) {
                $script:AutoInstallAfterDownload = $false
                $window.Dispatcher.BeginInvoke([Action]{
                    $btnInstall.RaiseEvent(
                        [System.Windows.RoutedEventArgs]::new(
                            [System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
                }, [System.Windows.Threading.DispatcherPriority]::Background) | Out-Null
            } elseif ($script:AutoInstallAfterDownload) {
                # Download başarısız - sonraki app'e geç
                $script:AutoInstallAfterDownload = $false
                if ($script:UpdateQueue -and $script:UpdateQueue.Count -gt 0) {
                    Start-NextUpdateInQueue
                }
            }
        }
    })

    if ($script:dlRunspaces.Count -gt 0) {
        $script:dlTimer.Start()
    } else {
        # Hepsi zaten vardı
        try { $script:dlPool.Close(); $script:dlPool.Dispose() } catch {}
        $btnDownload.IsEnabled = $true
        $btnReset.Content = (T 'BtnReset')
        $progMain.Value = 100
        Set-Status ("{0}/{1} file(s) ready -> {2}" -f $script:dlSuccess, $script:dlTotal, $script:dlPackagePath)
    }
})

# ─── Installation helpers (port of reference script's Invoke-Installation) ───────

# WinRT Deployment API tek seferlik yükleme bayrağı
$script:DeploymentApiReady = $false

function Initialize-DeploymentApi {
    if ($script:DeploymentApiReady) { return $true }
    try {
        [void][Windows.Management.Deployment.PackageManager,Windows.Management.Deployment,ContentType=WindowsRuntime]
        [void][Windows.Management.Deployment.AddPackageOptions,Windows.Management.Deployment,ContentType=WindowsRuntime]
        [void][Windows.Management.Deployment.DeploymentResult,Windows.Management.Deployment,ContentType=WindowsRuntime]
        [void][Windows.Foundation.Uri,Windows.Foundation,ContentType=WindowsRuntime]
        $script:DeploymentApiReady = $true
        return $true
    } catch {
        $script:DeploymentApiReady = $false
        return $false
    }
}

# Manifest okur ve identity + dep listesini döner
function Get-PackageManifestInfo {
    param([System.IO.FileInfo]$PackageFile)
    $r = @{
        Architecture = 'Unknown'
        MinOSVersion = 'Unknown'
        Dependencies = @()
        Identity     = $null
    }
    if ($PackageFile.Extension -notmatch 'appx|msix|bundle') { return $r }
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $zip = [System.IO.Compression.ZipFile]::OpenRead($PackageFile.FullName)
        $mEntry = $zip.Entries | Where-Object {
            $_.FullName -eq 'AppxManifest.xml' -or
            $_.FullName -eq 'AppxBundleManifest.xml' -or
            $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml'
        } | Select-Object -First 1
        if ($mEntry) {
            $rdr = New-Object System.IO.StreamReader($mEntry.Open())
            $xml = [xml]$rdr.ReadToEnd(); $rdr.Close()

            $idNode = $xml.SelectSingleNode("//*[local-name()='Identity']")
            if ($idNode) {
                $r.Identity = [PSCustomObject]@{
                    Name      = $idNode.GetAttribute('Name')
                    Publisher = $idNode.GetAttribute('Publisher')
                    Version   = $idNode.GetAttribute('Version')
                    Arch      = $idNode.GetAttribute('ProcessorArchitecture')
                }
                if ($r.Identity.Arch) { $r.Architecture = $r.Identity.Arch }
            }

            $tdf = $xml.SelectSingleNode("//*[local-name()='TargetDeviceFamily']")
            if ($tdf) {
                $minVer = $tdf.GetAttribute('MinVersion')
                if ($minVer) { $r.MinOSVersion = $minVer }
            }

            $depNodes = $xml.SelectNodes("//*[local-name()='PackageDependency']")
            $seen = @{}
            foreach ($dn in $depNodes) {
                $dName = $dn.GetAttribute('Name')
                $dMinV = $dn.GetAttribute('MinVersion')
                if (-not $dName) { continue }
                $key = "$dName|$dMinV"
                if ($seen.ContainsKey($key)) { continue }
                $seen[$key] = $true
                $r.Dependencies += [PSCustomObject]@{
                    Name       = $dName
                    MinVersion = $dMinV
                }
            }
        }
        $zip.Dispose()
    } catch {}
    return $r
}

# Package restricted-capability ya da Service içeriyor mu? -> TrustedInstaller gerekir
function Test-PackageNeedsElevation {
    param([string]$FilePath)
    if ($FilePath -notmatch '\.(appx|msix|appxbundle|msixbundle)$') { return $false }
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $zip = [System.IO.Compression.ZipFile]::OpenRead($FilePath)

        $checkManifestXml = {
            param($xml)
            $elevatedCaps = @('localSystemServices','packagedServices','backgroundMediaRecording',
                              'slapiQueryLicenseValue','unvirtualizedResources','modifiableApp')
            $capNodes = $xml.SelectNodes("//*[local-name()='Capability']")
            foreach ($cap in $capNodes) {
                if ($elevatedCaps -contains $cap.GetAttribute('Name')) { return $true }
            }
            $svcNodes = $xml.SelectNodes("//*[local-name()='Service']")
            if ($svcNodes.Count -gt 0) { return $true }
            return $false
        }

        if ($FilePath -match '\.(appxbundle|msixbundle)$') {
            # Bundle: child package manifest'ini kontrol et
            $bundleMan = $zip.Entries | Where-Object {
                $_.FullName -eq 'AppxBundleManifest.xml' -or
                $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml'
            } | Select-Object -First 1
            if ($bundleMan) {
                $rdr = New-Object System.IO.StreamReader($bundleMan.Open())
                $bxml = [xml]$rdr.ReadToEnd(); $rdr.Close()
                $pkgNode = $bxml.SelectNodes("//*[local-name()='Package']") |
                           Where-Object { $_.GetAttribute('Type') -eq 'application' } |
                           Select-Object -First 1
                if ($pkgNode) {
                    $childName = $pkgNode.GetAttribute('FileName')
                    $childEntry = $zip.Entries | Where-Object { $_.Name -eq $childName } | Select-Object -First 1
                    if ($childEntry) {
                        $childStream = $childEntry.Open()
                        $childZip = [System.IO.Compression.ZipArchive]::new($childStream)
                        $mEntry = $childZip.Entries | Where-Object { $_.FullName -eq 'AppxManifest.xml' } | Select-Object -First 1
                        if ($mEntry) {
                            $rdr2 = New-Object System.IO.StreamReader($mEntry.Open())
                            $xml = [xml]$rdr2.ReadToEnd(); $rdr2.Close()
                            $res = & $checkManifestXml $xml
                            $childZip.Dispose(); $childStream.Dispose(); $zip.Dispose()
                            return $res
                        }
                        $childZip.Dispose(); $childStream.Dispose()
                    }
                }
            }
        } else {
            $mEntry = $zip.Entries | Where-Object { $_.FullName -eq 'AppxManifest.xml' } | Select-Object -First 1
            if ($mEntry) {
                $rdr = New-Object System.IO.StreamReader($mEntry.Open())
                $xml = [xml]$rdr.ReadToEnd(); $rdr.Close()
                $zip.Dispose()
                return (& $checkManifestXml $xml)
            }
        }
        $zip.Dispose()
    } catch {}
    return $false
}

# WinRT async operation bekler, progress stream eder
function Wait-DeploymentOperation {
    param($Operation, [string]$PkgName, $Item)
    $lastPct = -1
    while ($Operation.Status -eq 0) {  # Started
        Start-Sleep -Milliseconds 200
        try {
            $prog = $Operation.Progress
            if ($prog -and $prog.percentage) {
                $pct = [int]$prog.percentage
                if ($pct -ne $lastPct) {
                    $lastPct = $pct
                    if ($Item) { Set-StatusBadge $Item ("COM {0}%" -f $pct) '#1E3A5F' '#93C5FD' }
                }
            }
        } catch {}
    }
    switch ($Operation.Status) {
        1 { return $Operation.GetResults() }  # Completed
        2 { throw 'Deployment cancelled' }
        3 {
            $res = $null
            try { $res = $Operation.GetResults() } catch {}
            $errTxt = if ($res -and $res.ErrorText) { $res.ErrorText } else { 'Deployment error' }
            $hr = if ($Operation.ErrorCode) { '0x{0:X8}' -f $Operation.ErrorCode.HResult } else { '' }
            throw ("{0} {1}" -f $errTxt, $hr).Trim()
        }
        default { throw "Unknown deployment status: $($Operation.Status)" }
    }
}

# Strategy 1: WinRT PackageManager COM API
function Invoke-ComDeployInstall {
    param([string]$PackagePath, [string[]]$DependencyPaths = @(), [bool]$AllUsers = $true, $Item = $null)
    $r = [PSCustomObject]@{ Success=$false; Reason=''; Method='Com' }
    if (-not (Initialize-DeploymentApi)) {
        $r.Reason = 'WinRT Deployment API not available'
        return $r
    }
    try {
        $pm = New-Object Windows.Management.Deployment.PackageManager
        $opts = New-Object Windows.Management.Deployment.AddPackageOptions
        try { $opts.DeferRegistrationWhenPackagesAreInUse = $true } catch {}
        try { $opts.ForceUpdateFromAnyVersion = $true } catch {}
        try { $opts.ForceAppShutdown = $true } catch {}
        foreach ($dp in $DependencyPaths) {
            try {
                $dpUri = New-Object Windows.Foundation.Uri $dp
                $opts.DependencyPackageUris.Add($dpUri)
            } catch {}
        }
        $pkgUri = New-Object Windows.Foundation.Uri $PackagePath
        $op = $pm.AddPackageByUriAsync($pkgUri, $opts)
        $pkgName = [System.IO.Path]::GetFileName($PackagePath)
        [void](Wait-DeploymentOperation -Operation $op -PkgName $pkgName -Item $Item)
        $r.Success = $true
        $r.Reason  = 'Installed via COM API'
        return $r
    } catch {
        $r.Reason = $_.Exception.Message
        return $r
    }
}

# HRESULT string'inden anlaşılır hata mesajı
function Resolve-AppxInstallError {
    param([string]$Msg, [string]$PackagePath = '')
    if ($PackagePath -and $PackagePath -match '\.(exe|msi)$') { return "Installer Error: $Msg" }
    $code = ''
    if ($Msg -match '(?:HRESULT|0x)[\s:]*(?:0x)?([0-9A-Fa-f]{8})') { $code = $matches[1].ToUpper() }
    $table = @{
        '80073D02' = 'Package in use by another process'
        '80073D06' = 'Higher version already installed'
        '80073CF9' = 'Register package failed'
        '80073CFF' = 'Required framework missing'
        '80073D01' = 'Signature verification failed'
        '80073CF3' = 'Package validation failed'
        '80073CF0' = 'Package could not be opened'
        '80073CF1' = 'Package not found'
        '80080204' = 'Package incompatible with current OS build'
        '800B0100' = 'Package is not signed (NO_SIGNATURE)'
        '800B0109' = 'Certificate not trusted (root not installed)'
        '800B010A' = 'Certificate chain could not be verified'
        '80070005' = 'Access denied (try TrustedInstaller)'
    }
    if ($code) {
        if ($table.ContainsKey($code)) { return "$($table[$code]) (0x$code)" }
        return "Install failed: 0x$code"
    }
    if ($Msg.Length -gt 100) { return 'Install failed: ' + $Msg.Substring(0, 100) + '...' }
    return "Install failed: $Msg"
}

# ─── Install Apps click handler ─────────────────────────────────────
$btnInstall.Add_Click({
    # Admin check - Add-AppxProvisionedPackage ve -AllUsers admin gerektirir
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) {
        $warnRes = Show-DarkDialog -Title (T 'AdminTitle') -Icon Info -Buttons YesNo `
            -Message (T 'AdminMsgInstall') `
            -Details (T 'AdminContinue')
        if ($warnRes -ne 'Yes') { return }
    }

    # ─── Install klasörünü belirle ───────────────────────────────────
    # Öncelik sırası:
    #   1. Son indirme klasörü (fetch+download yapılmışsa)
    #   2. Listedeki Browse'dan gelen yerel dosyaların klasörü
    #   3. Kullanıcı FolderBrowserDialog ile seçer
    $installRoot = $null

    # 1. Son indirme
    if (-not [string]::IsNullOrWhiteSpace($script:lastPackagePath) -and (Test-Path $script:lastPackagePath)) {
        $installRoot = $script:lastPackagePath
    }

    # 2. Listedeki yerel dosyalar (Browse ile eklenenler) - Url alanı mevcut bir dosya yolu ise
    if (-not $installRoot) {
        $localFromList = @($script:Packages |
            Where-Object { $_.Url -and (Test-Path -LiteralPath $_.Url -PathType Leaf -ErrorAction SilentlyContinue) } |
            Select-Object -First 1)
        if ($localFromList.Count -gt 0) {
            $installRoot = [System.IO.Path]::GetDirectoryName($localFromList[0].Url)
        }
    }

    # 3. Kullanıcıya sor
    if (-not $installRoot) {
        $fd = New-Object System.Windows.Forms.FolderBrowserDialog
        $fd.Description = 'Select folder containing .appx / .msix / .exe / .msi packages to install'
        $fd.ShowNewFolderButton = $false
        # Default olarak Desktop\StoreDownload varsa onu göster
        $defaultRoot = Join-Path ([Environment]::GetFolderPath('Desktop')) 'StoreDownload'
        if (Test-Path $defaultRoot) { $fd.SelectedPath = $defaultRoot }
        if ($fd.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $installRoot = $fd.SelectedPath
    }

    if (-not (Test-Path $installRoot)) {
        Set-Status "Install folder not found: $installRoot"
        return
    }

    Set-Status "Scanning: $installRoot"

    # ─── Paket dosyalarını topla ────────────────────────────────────
    $allFiles = @(Get-ChildItem -Path $installRoot -Include *.appx,*.appxbundle,*.msix,*.msixbundle,*.exe,*.msi -Recurse -ErrorAction SilentlyContinue)
    if ($allFiles.Count -eq 0) {
        Show-DarkDialog -Title (T 'NoPackagesTitle') -Icon Info -Buttons OK `
            -Message (T 'NoPackagesMsg') `
            -Details ((T 'NoPackagesDetails') -f $installRoot) | Out-Null
        Set-Status "No packages found in $installRoot"
        return
    }

    # ─── Listede olmayan dosyaları da listeye ekle (UI feedback için) ──
    foreach ($fi in $allFiles) {
        $exists = $script:Packages | Where-Object { $_.FileName -eq $fi.Name } | Select-Object -First 1
        if (-not $exists) {
            $item = New-Object PackageItem
            $item.FileName  = $fi.Name
            $item.Version   = '-'
            $item.SizeBytes = $fi.Length
            $item.SizeText  = Format-Size $fi.Length
            $item.Url       = $fi.FullName
            Set-StatusBadge $item 'Local' '#2A2419' '#FDE68A'
            $script:Packages.Add($item)
        }
    }

    # Snapshot - install loop $script:Packages'ı değiştirmemeli
    $packagesSnapshot = @($script:Packages)

    # Sınıflandır: bundles, standalone apps, framework deps, installers
    $frameworkPattern = 'Microsoft\.(NET\.Native|VCLibs|UI\.Xaml|WinJS|WindowsAppRuntime|WinAppRuntime)'
    $bundles    = @($allFiles | Where-Object { $_.Name -match '\.(appxbundle|msixbundle)$' })
    $singles    = @($allFiles | Where-Object { $_.Name -match '\.(appx|msix)$' -and $_.Name -notmatch 'BlockMap' })
    $installers = @($allFiles | Where-Object { $_.Name -match '\.(exe|msi)$' })

    $frameworkFiles  = @()
    $standaloneFiles = @()
    foreach ($sf in $singles) {
        $baseName = ($sf.Name -split '_')[0]
        if ($baseName -match $frameworkPattern) { $frameworkFiles += $sf }
        else                                    { $standaloneFiles += $sf }
    }

    # Kuyruk: bundles -> standalone apps -> installers
    # Framework files SADECE dep olarak kullanılır, kuyruğa girmez
    $installQueue = [System.Collections.ArrayList]@()
    foreach ($b in $bundles)         { [void]$installQueue.Add($b) }
    foreach ($s in $standaloneFiles) { [void]$installQueue.Add($s) }
    foreach ($i in $installers)      { [void]$installQueue.Add($i) }

    # Edge case: sadece framework dosyaları var -> bunları tek tek kur
    if ($installQueue.Count -eq 0 -and $frameworkFiles.Count -gt 0) {
        foreach ($ff in ($frameworkFiles | Sort-Object Length -Descending)) {
            [void]$installQueue.Add($ff)
        }
        $frameworkFiles = @()
    }

    $total      = $installQueue.Count
    $current    = 0
    $successCnt = 0
    $failCnt    = 0
    $sysProtected = 'Microsoft\.Copilot|Microsoft\.549981C3F5F10|Microsoft\.Windows\.Cortana'

    $btnInstall.IsEnabled  = $false
    $btnDownload.IsEnabled = $false
    $progMain.Value = 0

    foreach ($pkgFile in $installQueue) {
        $current++
        $pct = [Math]::Round(($current / [Math]::Max(1,$total)) * 100)
        $progMain.Value = $pct
        Set-Status ("$(T 'BtnInstall') {0}/{1}: {2}" -f $current, $total, $pkgFile.Name)

        # İlgili listview item'ını bul
        $item = $script:Packages | Where-Object { $_.FileName -eq $pkgFile.Name } | Select-Object -First 1

        # UI'yı pump et - status değişimi anında görünsün
        Pump-Dispatcher

        # ─── Sistem korumalı paketleri atla ──────────────────────────
        if ($pkgFile.Name -match $sysProtected) {
            if ($item) { Set-StatusBadge $item 'SKIPPED (system)' '#27272A' '#A1A1AA' }
            continue
        }

        # ─── OS build uyumluluk kontrolü ─────────────────────────────
        $manifestInfo = Get-PackageManifestInfo -PackageFile $pkgFile
        $currentBuild = [System.Environment]::OSVersion.Version.Build
        if ($manifestInfo.MinOSVersion -ne 'Unknown') {
            try {
                $requiredBuild = [int](($manifestInfo.MinOSVersion -split '\.')[2])
                if ($requiredBuild -gt $currentBuild) {
                    $failCnt++
                    $reason = "Requires build $requiredBuild (current: $currentBuild)"
                    if ($item) { Set-StatusBadge $item "INCOMPATIBLE" '#450A0A' '#FCA5A5' }
                    Add-HistoryEntry $pkgFile.Name (Format-Size $pkgFile.Length) 'Incompatible' '#450A0A' '#FCA5A5'
                    continue
                }
            } catch {}
        }

        # ─── Manifest dep'lerini dosyalara eşle ──────────────────────
        $matchedDepPaths = @()
        $missingDeps     = @()

        if ($manifestInfo.Dependencies.Count -gt 0) {
            foreach ($dep in $manifestInfo.Dependencies) {
                $minVer = [Version]'0.0.0.0'
                if ($dep.MinVersion) { try { $minVer = [Version]$dep.MinVersion } catch {} }

                # Klasördeki single paketlerde ara
                $candidates = @($singles | Where-Object {
                    $bn = ($_.Name -split '_')[0]
                    $bn -match [regex]::Escape($dep.Name)
                })

                if ($candidates.Count -gt 0) {
                    $best = $null; $bestVer = [Version]'0.0.0.0'
                    foreach ($c in $candidates) {
                        $parts = $c.Name -split '_'
                        if ($parts.Count -ge 2) {
                            try {
                                $v = [Version]$parts[1]
                                if ($v -ge $minVer -and $v -gt $bestVer) { $best = $c; $bestVer = $v }
                            } catch { if (-not $best) { $best = $c } }
                        } else {
                            if (-not $best) { $best = $c }
                        }
                    }
                    if ($best) { $matchedDepPaths += $best.FullName }
                    else      { $missingDeps += "$($dep.Name) (>= $minVer)" }
                } else {
                    # Sistemde zaten kurulu mu?
                    $installedPkg = Get-AppxPackage -Name "*$($dep.Name)*" -ErrorAction SilentlyContinue
                    $alreadyInstalled = $false
                    foreach ($p in $installedPkg) {
                        try { if ([Version]$p.Version -ge $minVer) { $alreadyInstalled = $true; break } } catch {}
                    }
                    if (-not $alreadyInstalled) { $missingDeps += "$($dep.Name) (>= $minVer)" }
                }
            }

            # Eksik dep uyarısı - Continue Anyway / Cancel
            if ($missingDeps.Count -gt 0) {
                $depsList = ($missingDeps | ForEach-Object { "  - $_" }) -join "`n"
                $res = Show-DarkDialog -Title (T 'MissingDepsTitle') -Icon Warning -Buttons YesNo `
                        -Message ((T 'MissingDepsMsg') -f $pkgFile.Name) `
                        -Details $depsList
                if ($res -ne 'Yes') {
                    if ($item) { Set-StatusBadge $item 'CANCELLED (deps)' '#27272A' '#A1A1AA' }
                    $failCnt++
                    continue
                }
            }

            # Dep dosyalarını UI'da işaretle
            foreach ($dp in $matchedDepPaths) {
                $dpName = [System.IO.Path]::GetFileName($dp)
                $dItem = $script:Packages | Where-Object { $_.FileName -eq $dpName } | Select-Object -First 1
                if ($dItem) { Set-StatusBadge $dItem 'DEP (auto)' '#1E3A5F' '#93C5FD' }
            }
        }

        # ─── Kurulum stratejileri ────────────────────────────────────
        $installed = $false
        $reason    = ''
        $ext       = $pkgFile.Extension.ToLower()

        if ($ext -eq '.exe' -or $ext -eq '.msi') {
            # Classic installer
            if ($item) { Set-StatusBadge $item 'INSTALLING (exe/msi)' '#2A2419' '#FDE68A' }

            Pump-Dispatcher
            try {
                $pInfo = New-Object System.Diagnostics.ProcessStartInfo
                if ($ext -eq '.msi') {
                    $pInfo.FileName = 'msiexec.exe'
                    $pInfo.Arguments = "/i `"$($pkgFile.FullName)`" /qn /norestart"
                } else {
                    $pInfo.FileName = $pkgFile.FullName
                    $pInfo.Arguments = '/silent /install'
                }
                $pInfo.Verb = 'runas'
                $pInfo.WindowStyle = 'Hidden'
                $proc = [System.Diagnostics.Process]::Start($pInfo)
                $proc.WaitForExit()
                if ($proc.ExitCode -eq 0 -or $proc.ExitCode -eq 3010) {
                    $installed = $true
                    $reason = "Installer Success (exit $($proc.ExitCode))"
                } else {
                    $reason = "Installer exit code $($proc.ExitCode)"
                }
            } catch {
                $reason = "Launch failed: $($_.Exception.Message)"
            }
        } else {
            # MSIX/APPX/BUNDLE - strateji zinciri
            $needsElev = Test-PackageNeedsElevation -FilePath $pkgFile.FullName

            # ── Strategy 1: COM API (allUsers + normal capabilities) ──
            if (-not $needsElev) {
                if ($item) { Set-StatusBadge $item 'INSTALLING (COM)' '#2A2419' '#FDE68A' }

                Pump-Dispatcher
                $comRes = Invoke-ComDeployInstall -PackagePath $pkgFile.FullName `
                                                  -DependencyPaths $matchedDepPaths `
                                                  -AllUsers $true -Item $item
                if ($comRes.Success) {
                    $installed = $true
                    $reason = $comRes.Reason
                } else {
                    $reason = $comRes.Reason
                }
            }

            # ── Strategy 2: Add-AppxProvisionedPackage (all-users classic) ──
            if (-not $installed -and -not $needsElev) {
                if ($item) { Set-StatusBadge $item 'INSTALLING (Provision)' '#2A2419' '#FDE68A' }

                Pump-Dispatcher
                try {
                    $params = @{ Online=$true; PackagePath=$pkgFile.FullName; SkipLicense=$true; ErrorAction='Stop' }
                    if ($matchedDepPaths.Count -gt 0) { $params['DependencyPackagePath'] = [string[]]$matchedDepPaths }
                    Add-AppxProvisionedPackage @params | Out-Null
                    $installed = $true
                    $reason = 'Installed via Add-AppxProvisionedPackage (all users)'
                } catch {
                    $reason = "Provision: $($_.Exception.Message)"
                }
            }

            # ── Strategy 3: Add-AppxPackage (-AllUsers, needs admin) ──
            if (-not $installed) {
                if ($item) { Set-StatusBadge $item 'INSTALLING (AllUsers)' '#2A2419' '#FDE68A' }

                Pump-Dispatcher
                try {
                    $params = @{
                        Path                       = $pkgFile.FullName
                        ErrorAction                = 'Stop'
                        ForceApplicationShutdown   = $true
                        ForceUpdateFromAnyVersion  = $true
                    }
                    if ($matchedDepPaths.Count -gt 0) { $params['DependencyPath'] = [string[]]$matchedDepPaths }
                    $cmdInfo = Get-Command Add-AppxPackage -ErrorAction SilentlyContinue
                    if ($cmdInfo -and $cmdInfo.Parameters.ContainsKey('AllUsers')) { $params['AllUsers'] = $true }
                    Add-AppxPackage @params
                    $installed = $true
                    $reason = 'Installed via Add-AppxPackage (all users)'
                } catch {
                    $reason = "AllUsers: $($_.Exception.Message)"
                }
            }

            # ── Strategy 4: Add-AppxPackage current user (son çare) ──
            if (-not $installed) {
                if ($item) { Set-StatusBadge $item 'INSTALLING (User)' '#2A2419' '#FDE68A' }

                Pump-Dispatcher
                try {
                    $params = @{
                        Path                       = $pkgFile.FullName
                        ErrorAction                = 'Stop'
                        ForceApplicationShutdown   = $true
                        ForceUpdateFromAnyVersion  = $true
                    }
                    if ($matchedDepPaths.Count -gt 0) { $params['DependencyPath'] = [string[]]$matchedDepPaths }
                    Add-AppxPackage @params
                    $installed = $true
                    $reason = 'Installed for current user'
                } catch {
                    $reason = "User fallback: $($_.Exception.Message)"
                }
            }
        }

        # ─── UI güncelle ─────────────────────────────────────────────
        if ($installed) {
            $successCnt++
            if ($item) { Set-StatusBadge $item 'INSTALLED' '#14532D' '#86EFAC' }
            # Dep dosyalarını da "installed" işaretle
            foreach ($dp in $matchedDepPaths) {
                $dpName = [System.IO.Path]::GetFileName($dp)
                $dItem = $script:Packages | Where-Object { $_.FileName -eq $dpName } | Select-Object -First 1
                if ($dItem) { Set-StatusBadge $dItem 'DEP OK' '#14532D' '#86EFAC' }
            }
            Add-HistoryEntry $pkgFile.Name (Format-Size $pkgFile.Length) 'Installed' '#14532D' '#86EFAC'
        } else {
            $failCnt++
            $resolvedReason = Resolve-AppxInstallError -Msg $reason -PackagePath $pkgFile.FullName
            if ($item) { Set-StatusBadge $item 'FAILED' '#450A0A' '#FCA5A5' }
            Add-HistoryEntry $pkgFile.Name (Format-Size $pkgFile.Length) 'Failed' '#450A0A' '#FCA5A5'
        }
    }

    $progMain.Value = 100
    Set-Status (((T 'InstallResultTitle') + ": {0}/{1}") -f $successCnt, ($successCnt + $failCnt))
    $btnInstall.IsEnabled  = $true
    $btnDownload.IsEnabled = $true

    # ── Update kuyruğu içindeyiz ─ sessizce sonraki app'e geç ────
    $inUpdateQueue = ($script:UpdateQueue -and $script:UpdateQueue.Count -gt 0) -or `
                     ($script:UpdateQueueTotal -gt 0 -and $script:UpdateQueueDone -lt $script:UpdateQueueTotal)
    if ($inUpdateQueue) {
        # Summary dialog bastırılır, kuyruk sessizce devam eder
        if ($script:UpdateQueue -and $script:UpdateQueue.Count -gt 0) {
            $window.Dispatcher.BeginInvoke([Action]{ Start-NextUpdateInQueue },
                [System.Windows.Threading.DispatcherPriority]::Background) | Out-Null
        } else {
            # Son app de bitti
            Start-NextUpdateInQueue
        }
        return
    }

    # Normal Install Apps - özet dialog göster
    if ($failCnt -gt 0) {
        Show-DarkDialog -Title (T 'InstallResultTitle') -Icon Warning -Buttons OK `
            -Message (T 'InstallResultIssues') `
            -Details ((T 'InstallResultDetails') -f $successCnt, $failCnt) | Out-Null
    } elseif ($successCnt -gt 0) {
        Show-DarkDialog -Title (T 'InstallResultTitle') -Icon Success -Buttons OK `
            -Message ((T 'InstallResultSuccess') -f $successCnt) | Out-Null
    }
})

$btnOpenFolder.Add_Click({
    if (Test-Path $script:DownloadFolder) { Start-Process explorer.exe $script:DownloadFolder }
})

# ── Uygulama başlat ─────────────────────────────────────────────────
# Kaydedilen ayarları UI'a uygula
$script:CurrentTheme = $script:AppSettings.Theme
Apply-Language
Apply-Theme -ThemeName $script:AppSettings.Theme
Update-ActionButtonsState
Set-Status ($script:Strings[$script:Lang].StatusReady)

# Settings sekmesi UI'ını güncelle
if ($lblDlFolder)      { $lblDlFolder.Text = $script:DownloadFolder }
if ($cmbSettingsLang)  { $cmbSettingsLang.SelectedIndex = if ($script:Lang -eq 'EN') { 0 } else { 1 } }
if ($cmbArch) {
    $archIdx = @('x64','x86','ARM64','ARM').IndexOf($script:AppSettings.DefaultArch)
    if ($archIdx -ge 0) { $cmbArch.SelectedIndex = $archIdx }
}
if ($cmbRing) {
    $ringIdx = @('Retail','Preview','Fast','Slow').IndexOf($script:AppSettings.DefaultRing)
    if ($ringIdx -ge 0) { $cmbRing.SelectedIndex = $ringIdx }
}
if ($cmbInstalledRing) {
    $ringIdx = @('Retail','Preview','Fast','Slow').IndexOf($script:AppSettings.DefaultRing)
    if ($ringIdx -ge 0) { $cmbInstalledRing.SelectedIndex = $ringIdx }
}

# Pencere kapanışında ayarları kaydet
$window.Add_Closing({
    Save-AppSettings
})

# Göster
$null = $window.ShowDialog()