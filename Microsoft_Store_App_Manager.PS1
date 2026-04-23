#Requires -Version 5.1
#Requires -Modules Microsoft.PowerShell.Utility

# ── Language / Dil ──────────────────────────────────────────────────
$script:Lang = 'EN'  # 'EN' or 'TR'

$script:Strings = @{
    EN = @{
        # Window title
        AppTitle                = 'Microsoft Store App Manager 1.7.0'
        # Group labels
        GrpPackage              = 'Choose Package'
        GrpArch                 = 'Architecture (System: {0})'
        GrpRing                 = 'Ring'
        # Labels
        LblPasteUrl             = 'Paste Microsoft Store URL or Product ID:'
        # Buttons – main
        BtnFetch                = 'Fetch Package Information'
        BtnCheckInstalled       = 'Check Installed Apps'
        BtnSelectAll            = 'Select All'
        BtnDeselectAll          = 'Deselect All'
        BtnDownload             = 'Download Selected'
        BtnOpenFolder           = 'Open Download Folder'
        BtnInstallApps          = 'Install Apps'
        BtnDownloadAll          = 'Download All'
        BtnReset                = 'Reset'
        BtnBrowsePkg            = 'Browse Packages'
        BtnCancelDownload       = 'Cancel Download'
        BtnCancelling           = 'Cancelling...'
        BtnLang                 = 'TR'
        # ListView columns
        ColPackage              = 'Package'
        ColVersion              = 'Version'
        ColSize                 = 'Size'
        ColStatus               = 'Status'
        # Ring labels
        RingRetail              = 'Retail'
        RingPreview             = 'Preview'
        RingFast                = 'Fast'
        RingSlow                = 'Slow'
        # Status messages
        StatusReady             = 'Ready'
        StatusFetching          = 'Fetching package information...'
        StatusProcessing        = 'Processing package information...'
        StatusReadyToDownload   = 'Ready to download'
        StatusSelected          = 'Selected'
        StatusAlreadyExists     = 'Already exists - skipping'
        StatusDownloading       = 'Downloading: {0}'
        StatusDownloaded        = 'Downloaded ({0} MB)'
        StatusDownloadFailed    = 'Download failed: {0}'
        StatusDownloadCancelled = 'Download cancelled'
        StatusNoUrl             = 'No download URL - use Fetch first'
        StatusNotFound          = 'Not found in Store'
        StatusNoFiles           = 'No new files downloaded (already exist)'
        StatusDone              = 'Downloaded {0} file(s) → {1}'
        StatusFetched           = 'Fetched: {0} latest package(s), {1} {2}, {3} older version(s)'
        StatusDepWord           = 'dependency'
        StatusDepsWord          = 'dependencies'
        StatusInstalling        = 'Installing packages...'
        StatusInstallDone       = 'Installation completed ({0} success, {1} failed)'
        StatusInstallNoPkg      = 'No packages found. Please download packages first.'
        StatusInstallDepAuto    = 'Auto-installing dependencies...'
        StatusInstallDepMissing = 'Missing dependencies detected:'
        StatusInstallDepConfirm = 'The following dependencies are required but were not downloaded:{0}Install anyway with available dependencies?'
        # Drag-drop
        StatusDropReady         = 'Dropped: ready to install'
        StatusDropDep           = 'Dependency (dropped)'
        StatusDropScanning      = 'Scanning dropped files...'
        StatusDropAdded         = '{0} package(s) added via drag && drop'
        StatusDropNone          = 'No valid AppX/MSIX packages found in dropped items'
        StatusDropInstalling    = 'Installing dropped packages...'
        StatusScanning          = 'Scanning installed applications (all users)...'
        StatusUpdateDone        = 'Update complete: {0} updated, {1} skipped, {2} failed'
        StatusErrorOccurred     = 'Error occurred'
        StatusReadingManifest   = 'Reading manifest...'
        # Dialog – Check Installed Apps
        DlgCheckTitle           = 'Check Installed Applications'
        DlgAppsFound            = '{0} apps found  |  Install for ALL users'
        DlgSearch               = 'Search...'
        DlgSelectAll            = 'Select All'
        DlgRingLabel            = 'Ring:'
        DlgStoreLoading         = 'Fetching Store versions...'
        DlgStoreLoaded          = 'Store versions loaded ({0})'
        DlgColApp               = 'Application'
        DlgColInstVer           = 'Installed Ver'
        DlgColStoreVer          = 'Store Ver'
        DlgColFamily            = 'Package Family'
        DlgColArch              = 'Arch'
        DlgCancel               = 'Cancel'
        DlgUpdateSelected       = 'Update Selected'
        DlgInstallMode          = 'Install:'
        DlgInstallAllUsers      = 'All Users'
        DlgInstallCurrentUser   = 'Current User'
        StatusIncompatTrying     = 'Build incompatible, trying older version...'
        StatusIncompatNoCompat   = 'No compatible version found for this OS build'
        StatusIncompatRingSearch = 'Searching other rings for compatible version...'
        # Context menu
        CtxCopyName             = 'Copy File Name'
        CtxCopyVersion          = 'Copy Version'
        CtxCopyUrl              = 'Copy Download URL'
        CtxCopyStoreId          = 'Copy Store ID'
        CtxSelectVersion        = 'Select Version to Download...'
        CtxFileInfo             = 'File Information...'
        CtxOpenUrl              = 'Open URL in Browser'
        CtxOpenStore            = 'Open in Microsoft Store'
        CtxSelectItem           = 'Select / Deselect'
        # Status tags
        TagOk                   = '[OK]'
        TagFail                 = '[FAIL]'
        TagSkip                 = '[SKIP]'
        TagCancel               = '[CANCEL]'
        StatusOkAllUsers        = 'Installed for all users'
        StatusOkTI              = 'Installed via TrustedInstaller'
        StatusOkUser            = 'Installed (current user)'
        StatusOkDep             = 'Dependency resolved'
        StatusOkAlready         = 'Already current (v{0})'
        StatusSkipSystem        = 'System-protected'
        StatusSkipAccess        = 'Access denied (0x80070005)'
        StatusCancelDeps        = 'Missing dependencies'
        ErrIncompatible         = 'Incompatible: requires build'
        # File info dialog
        FiTitle                 = 'File Information'
        FiCopyAll               = 'Copy All'
        FiCopyUrl               = 'Copy URL'
        FiClose                 = 'Close'
        # Version picker
        VpTitle                 = 'Select Version - {0}'
        VpColVersion            = 'Version'
        VpColFile               = 'File Name'
        VpColCat                = 'Category'
        VpSelect                = 'Select This Version'
        VpCancel                = 'Cancel'
        VpNoData                = 'No version data available. Please use Fetch Package Information first.'
        # Errors / info
        ErrNoPackage            = 'Please enter either a Store URL or select a package.'
        ErrNoSelection          = 'Please select at least one package to download.'
        ErrNoDownloads          = 'No packages were downloaded. Select packages with Fetch Package Information first.'
        ErrNoFolder             = 'Download folder not found. Please download packages first.'
        MsgSplash               = 'Please wait...'
        MsgFetchingVersions     = 'Fetching Store versions ({0})...'
        # About dialog
        AboutTitle              = 'About'
        AboutVersion            = 'Version 1.7.0'
        AboutDeveloperLabel     = 'Developer:'
        AboutWebsiteLabel       = 'Website:'
        AboutClose              = 'Close'
        MsgOk                   = 'OK'
        # Uninstall dialog
        UninstallMenuItem       = 'Uninstall Application'
        UninstallTitle          = 'Uninstall Application'
        UninstallConfirm        = "'{0}' will be completely removed from your computer.`n`nAre you sure you want to continue?"
        UninstallYes            = 'Yes, Uninstall'
        UninstallNo             = 'Cancel'
        UninstallInProgress     = 'Uninstalling: {0}...'
        UninstallSuccess        = 'Uninstalled: {0}'
        UninstallFailed         = 'Failed to uninstall: {0}'
        UninstallSplashMsg      = 'Uninstalling {0}...'
        # Install splash / result dialog
        InstallSplashMsg        = 'Installing packages...'
        InstallResultTitle      = 'Installation Result'
        InstallResultSuccess    = 'All packages installed successfully for ALL users!'
        InstallResultIssues     = "Installation completed with issues:`n`n{0}"
        # Hardened install (reference-inspired)
        StatusDeployComInit     = 'Initialising deployment engine...'
        StatusDeployComRunning  = 'Deploying via PackageManager COM API...'
        StatusDeployComProgress = 'Deploying: {0} ({1}%)'
        StatusSigningPackage    = 'Package is unsigned - generating self-signed certificate...'
        StatusSigningDone       = 'Self-signed certificate installed to trusted root'
        StatusSigningFailed     = 'Signing failed: {0}'
        StatusOkViaCom          = 'Installed via PackageManager COM API'
        StatusOkViaComSigned    = 'Installed via PackageManager (self-signed)'
        StatusFallbackProvision = 'Falling back to Add-AppxProvisionedPackage...'
        StatusFallbackTI        = 'Falling back to TrustedInstaller...'
        StatusFallbackUser      = 'Falling back to current-user install...'
    }
    TR = @{
        AppTitle                = 'Microsoft Mağaza Uygulama Yöneticisi 1.7.0'
        GrpPackage              = 'Paket Seç'
        GrpArch                 = 'Mimari (Sistem: {0})'
        GrpRing                 = 'Kanal'
        LblPasteUrl             = 'Microsoft Store URL veya Ürün Kimliği yapıştırın:'
        BtnFetch                = 'Paket Bilgisini Getir'
        BtnCheckInstalled       = 'Yüklü Uygulamaları Denetle'
        BtnSelectAll            = 'Tümünü Seç'
        BtnDeselectAll          = 'Seçimi Kaldır'
        BtnDownload             = 'Seçilenleri İndir'
        BtnOpenFolder           = 'İndirme Klasörünü Aç'
        BtnInstallApps          = 'Uygulamaları Kur'
        BtnReset                = 'Sıfırla'
        BtnBrowsePkg            = 'Paket Seç'
        BtnCancelDownload       = 'İndirmeyi İptal Et'
        BtnCancelling           = 'İptal ediliyor...'
        BtnLang                 = 'EN'
        ColPackage              = 'Paket'
        ColVersion              = 'Sürüm'
        ColSize                 = 'Boyut'
        ColStatus               = 'Durum'
        RingRetail              = 'Kararlı'
        RingPreview             = 'Önizleme'
        RingFast                = 'Hızlı'
        RingSlow                = 'Yavaş'
        StatusReady             = 'Hazır'
        StatusFetching          = 'Paket bilgisi getiriliyor...'
        StatusProcessing        = 'Paket bilgisi işleniyor...'
        StatusReadyToDownload   = 'İndirmeye hazır'
        StatusSelected          = 'Seçildi'
        StatusAlreadyExists     = 'Zaten var - atlanıyor'
        StatusDownloading       = 'İndiriliyor: {0}'
        StatusDownloaded        = 'İndirildi ({0} MB)'
        StatusDownloadFailed    = 'İndirme hatası: {0}'
        StatusDownloadCancelled = 'İndirme iptal edildi'
        StatusNoUrl             = 'İndirme URL bulunamadı - önce Getir yapın'
        StatusNotFound          = 'Mağazada bulunamadı'
        StatusNoFiles           = 'Yeni dosya indirilmedi (zaten mevcut)'
        StatusDone              = '{0} dosya indirildi → {1}'
        StatusFetched           = 'Getirildi: {0} güncel paket, {1} {2}, {3} eski sürüm'
        StatusDepWord           = 'bağımlılık'
        StatusDepsWord          = 'bağımlılık'
        StatusInstalling        = 'Paketler yükleniyor...'
        StatusInstallDone       = 'Kurulum tamamlandı ({0} başarılı, {1} başarısız)'
        StatusInstallNoPkg      = 'Paket bulunamadı. Lütfen önce paket indirin.'
        StatusInstallDepAuto    = 'Bağımlılıklar otomatik kuruluyor...'
        StatusInstallDepMissing = 'Eksik bağımlılıklar algılandı:'
        StatusInstallDepConfirm = 'Aşağıdaki bağımlılıklar gerekli ancak indirilmemiş:{0}Mevcut bağımlılıklarla yine de kurulsun mu?'
        BtnDownloadAll          = 'Hepsini İndir'
        BtnYes                  = 'Evet'
        # Sürükle-bırak
        StatusDropReady         = 'Bırakıldı: kurulmaya hazır'
        StatusDropDep           = 'Bağımlılık (bırakılan)'
        StatusDropScanning      = 'Bırakılan dosyalar taranıyor...'
        StatusDropAdded         = '{0} paket sürükle-bırak ile eklendi'
        StatusDropNone          = 'Bırakılan öğelerde geçerli AppX/MSIX paketi bulunamadı'
        StatusDropInstalling    = 'Bırakılan paketler kuruluyor...'
        StatusScanning          = 'Yüklü uygulamalar taranıyor (tüm kullanıcılar)...'
        StatusUpdateDone        = 'Güncelleme tamamlandı: {0} güncellendi, {1} atlandı, {2} başarısız'
        StatusErrorOccurred     = 'Hata oluştu'
        StatusReadingManifest   = 'Manifest okunuyor...'
        DlgCheckTitle           = 'Yüklü Uygulamaları Denetle'
        DlgAppsFound            = '{0} uygulama bulundu  |  TÜM kullanıcılara kur'
        DlgSearch               = 'Ara...'
        DlgSelectAll            = 'Tümünü Seç'
        DlgRingLabel            = 'Kanal:'
        DlgStoreLoading         = 'Mağaza sürümleri getiriliyor...'
        DlgStoreLoaded          = 'Mağaza sürümleri yüklendi ({0})'
        DlgColApp               = 'Uygulama'
        DlgColInstVer           = 'Yüklü Sürüm'
        DlgColStoreVer          = 'Mağaza Sürümü'
        DlgColFamily            = 'Paket Ailesi'
        DlgColArch              = 'Mimari'
        DlgCancel               = 'İptal'
        DlgUpdateSelected       = 'Seçilenleri Güncelle'
        DlgInstallMode          = 'Kurulum:'
        DlgInstallAllUsers      = 'Tüm Kullanıcılar'
        DlgInstallCurrentUser   = 'Aktif Kullanıcı'
        StatusIncompatTrying     = 'Build uyumsuz, önceki sürüm deneniyor...'
        StatusIncompatNoCompat   = 'Bu OS build için uyumlu sürüm bulunamadı'
        StatusIncompatRingSearch = 'Diğer kanallarda uyumlu sürüm aranıyor...'
        CtxCopyName             = 'Dosya Adını Kopyala'
        CtxCopyVersion          = 'Sürümü Kopyala'
        CtxCopyUrl              = 'İndirme URL Kopyala'
        CtxCopyStoreId          = 'Mağaza ID Kopyala'
        CtxSelectVersion        = 'İndirilecek Sürümü Seç...'
        CtxFileInfo             = 'Dosya Bilgisi...'
        CtxOpenUrl              = 'URL Tarayıcıda Aç'
        CtxOpenStore            = 'Microsoft Mağazada Aç'
        CtxSelectItem           = 'Seç / Kaldır'
        FiTitle                 = 'Dosya Bilgisi'
        FiCopyAll               = 'Tümünü Kopyala'
        FiCopyUrl               = 'URL Kopyala'
        FiClose                 = 'Kapat'
        VpTitle                 = 'Sürüm Seç - {0}'
        VpColVersion            = 'Sürüm'
        VpColFile               = 'Dosya Adı'
        VpColCat                = 'Kategori'
        VpSelect                = 'Bu Sürümü Seç'
        VpCancel                = 'İptal'
        VpNoData                = 'Sürüm verisi yok. Lütfen önce Paket Bilgisini Getir.'
        ErrNoPackage            = 'Lütfen bir Store URL girin veya paket seçin.'
        ErrNoSelection          = 'Lütfen indirmek için en az bir paket seçin.'
        ErrNoDownloads          = 'Hiç paket indirilmedi. Önce Paket Bilgisini Getir ile seçim yapın.'
        ErrNoFolder             = 'İndirme klasörü bulunamadı. Lütfen önce paket indirin.'
        MsgSplash               = 'Lütfen bekleyin...'
        MsgFetchingVersions     = 'Mağaza sürümleri getiriliyor ({0})...'
        # Hakkında penceresi
        AboutTitle              = 'Hakkında'
        AboutVersion            = 'Sürüm 1.7.0'
        AboutDeveloperLabel     = 'Geliştirici:'
        AboutWebsiteLabel       = 'Web Sitesi:'
        AboutClose              = 'Kapat'
        MsgOk                   = 'Tamam'
        # Kaldırma penceresi
        UninstallMenuItem       = 'Uygulamayı Kaldır'
        UninstallTitle          = 'Uygulamayı Kaldır'
        UninstallConfirm        = "'{0}' uygulaması bilgisayarınızdan tamamen kaldırılacak.`n`nDevam etmek istiyor musunuz?"
        UninstallYes            = 'Evet, Kaldır'
        UninstallNo             = 'İptal'
        UninstallInProgress     = 'Kaldırılıyor: {0}...'
        UninstallSuccess        = 'Kaldırıldı: {0}'
        UninstallFailed         = 'Kaldırılamadı: {0}'
        UninstallSplashMsg      = '{0} kaldırılıyor...'
        # Kurulum splash / sonuç penceresi
        InstallSplashMsg        = 'Paketler kuruluyor...'
        InstallResultTitle      = 'Kurulum Sonucu'
        InstallResultSuccess    = 'Tüm paketler TÜM kullanıcılar için başarıyla kuruldu!'
        InstallResultIssues     = "Kurulum sorunlarla tamamlandı:`n`n{0}"
        # Güçlendirilmiş kurulum (referans esinli)
        StatusDeployComInit     = 'Dağıtım motoru başlatılıyor...'
        StatusDeployComRunning  = 'PackageManager COM API ile kuruluyor...'
        StatusDeployComProgress = 'Kuruluyor: {0} (%{1})'
        StatusSigningPackage    = 'Paket imzasız - kendinden imzalı sertifika oluşturuluyor...'
        StatusSigningDone       = 'Kendinden imzalı sertifika güvenilir köke yüklendi'
        StatusSigningFailed     = 'İmzalama başarısız: {0}'
        StatusOkViaCom          = 'PackageManager COM API ile kuruldu'
        StatusOkViaComSigned    = 'PackageManager ile kuruldu (kendinden imzalı)'
        StatusFallbackProvision = 'Add-AppxProvisionedPackage''a geri dönülüyor...'
        StatusFallbackTI        = 'TrustedInstaller''a geri dönülüyor...'
        StatusFallbackUser      = 'Geçerli kullanıcı kurulumuna geri dönülüyor...'
    }
}

function T {
    param([string]$Key)
    $s = $script:Strings[$script:Lang][$Key]
    if (-not $s) { $s = $script:Strings['EN'][$Key] }
    if (-not $s) { return $Key }
    return $s
}

# ── APPX Error Code → Description Map ─────────────────────────────
$script:AppxErrors = @{
    EN = @{
        '80070002'='File or path is not found'; '8007000B'='Package is not correctly formatted'
        '80070057'='One or more arguments are not valid'; '80070005'='Access denied - system protected'
        '80073CF0'='Package could not be opened'; '80073CF1'='Package not found'
        '80073CF2'='Package data is not valid'; '80073CF3'='Package failed dependency or conflict validation'
        '80073CF4'='Not enough disk space'; '80073CF5'='Network failure'; '80073CF6'='Cannot be registered'
        '80073CF7'='Cannot be unregistered'; '80073CF8'='Cancelled by user'; '80073CF9'='Install failed'
        '80073CFA'='Removal failed'; '80073CFB'='Already exists (reinstall blocked)'
        '80073CFC'='Cannot start - try reinstalling'; '80073CFD'='Prerequisite not satisfied'
        '80073CFE'='Repository corrupted'; '80073CFF'='Developer license or sideloading required'
        '80073D00'='Currently updating'; '80073D01'='Blocked by policy'; '80073D02'='Resources in use'
        '80073D06'='Cannot downgrade - higher version installed'; '80073D0A'='Firewall not running'
        '80073D10'='Wrong processor architecture'; '80073D11'='Sideload limit exceeded'
        '80080200'='Packaging API internal error'; '80080203'='Missing required file'
        '80080204'='AppxManifest.xml is not valid'; '80080205'='AppxBlockMap.xml is not valid'
        '80080206'='Package contents corrupted'; '800B0100'='No signature present'
        '800B0109'='Untrusted root certificate'; '800B010A'='Certificate chain error'
    }
    TR = @{
        '80070002'='Dosya veya yol bulunamadı'; '8007000B'='Paket doğru biçimlendirilmemiş'
        '80070057'='Bir veya daha fazla argüman geçersiz'; '80070005'='Erişim reddedildi - sistem korumalı'
        '80073CF0'='Paket açılamadı'; '80073CF1'='Paket bulunamadı'
        '80073CF2'='Paket verisi geçersiz'; '80073CF3'='Paket bağımlılık veya çakışma doğrulamasından geçemedi'
        '80073CF4'='Yeterli disk alanı yok'; '80073CF5'='Ağ hatası'; '80073CF6'='Kaydedilemiyor'
        '80073CF7'='Kaydı silinemiyor'; '80073CF8'='Kullanıcı tarafından iptal edildi'; '80073CF9'='Kurulum başarısız'
        '80073CFA'='Kaldırma başarısız'; '80073CFB'='Zaten mevcut (yeniden yükleme engellendi)'
        '80073CFC'='Başlatılamıyor - yeniden yüklemeyi deneyin'; '80073CFD'='Önkoşul karşılanmadı'
        '80073CFE'='Depo bozulmuş'; '80073CFF'='Geliştirici lisansı veya dışarıdan yükleme (sideloading) gerekli'
        '80073D00'='Şu anda güncelleniyor'; '80073D01'='İlke tarafından engellendi'; '80073D02'='Kaynaklar kullanımda'
        '80073D06'='Sürüm düşürülemiyor - daha yüksek bir sürüm yüklü'; '80073D0A'='Güvenlik duvarı çalışmıyor'
        '80073D10'='Yanlış işlemci mimarisi'; '80073D11'='Dışarıdan yükleme sınırı aşıldı'
        '80080200'='Paketleme API''si dahili hatası'; '80080203'='Gerekli dosya eksik'
        '80080204'='AppxManifest.xml geçersiz'; '80080205'='AppxBlockMap.xml geçersiz'
        '80080206'='Paket içeriği bozulmuş'; '800B0100'='İmza mevcut değil'
        '800B0109'='Güvenilmeyen kök sertifikası'; '800B010A'='Sertifika zinciri hatası'
    }
}
$script:BuildIncompatErrors = @('80080204','80073CF3','80073CF2')

function Resolve-AppxError {
    param([string]$ErrorMessage, [string]$PackagePath = "")
    $code = ""
    if ($PackagePath -and $PackagePath -match '\.(exe|msi)$') { return "$(T 'TagFail') Installer Error: $ErrorMessage" }
    if ($ErrorMessage -match '(?:HRESULT|0x)[\s:]*(?:0x)?([0-9A-Fa-f]{8})') { $code = $matches[1].ToUpper() }
    
    $failTag = T 'TagFail'

    if ($code -eq '80080204' -and $PackagePath -and (Test-Path $PackagePath -ErrorAction SilentlyContinue)) {
        if ([System.IO.Path]::GetExtension($PackagePath).ToLower() -match 'bundle') {
            try {
                $minBuild = Get-PackageMinOSBuild -FilePath $PackagePath
                $cb = [System.Environment]::OSVersion.Version.Build
                if ($minBuild -gt 0 -and $minBuild -gt $cb) { 
                    return "$failTag $(T 'ErrIncompatible') $minBuild (current: $cb)" 
                }
            } catch {}
        }
    }
    if ($code) {
        $desc = $script:AppxErrors[$script:Lang][$code]
        if ($desc) { return "$failTag $desc (0x$code)" }
        return "$failTag 0x$code"
    }
    return "$failTag " + $ErrorMessage.Substring(0, [Math]::Min(80, $ErrorMessage.Length))
}

function Get-PackageMinOSBuild {
    param([string]$FilePath)
    if ($FilePath -notmatch '\.(appx|msix|bundle)$') { return 0 }
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $zip = [System.IO.Compression.ZipFile]::OpenRead($FilePath)
        $mEntry = $zip.Entries | Where-Object {
            $_.FullName -eq 'AppxBundleManifest.xml' -or
            $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml' -or
            $_.FullName -eq 'AppxManifest.xml'
        } | Select-Object -First 1
        if ($mEntry) {
            $rdr = New-Object System.IO.StreamReader($mEntry.Open())
            $xml = [xml]$rdr.ReadToEnd(); $rdr.Close()
            $tdf = $xml.SelectSingleNode("//*[local-name()='TargetDeviceFamily']")
            if ($tdf) {
                $minVer = $tdf.GetAttribute("MinVersion")
                if ($minVer) { $zip.Dispose(); return [int](($minVer -split '\.')[2]) }
            }
        }
        $zip.Dispose()
    } catch {}
    return 0
}

# Detects whether a package requires TrustedInstaller/elevated install
# by checking for restricted capabilities that register system services
function Test-PackageNeedsElevation {
    param([string]$FilePath)
    if ($FilePath -notmatch '\.(appx|msix|appxbundle|msixbundle)$') { return $false }
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $zip = [System.IO.Compression.ZipFile]::OpenRead($FilePath)

        # For bundles: look inside the first non-scale child package
        $manifestEntry = $null
        if ($FilePath -match '\.(appxbundle|msixbundle)$') {
            # Read bundle manifest to get child package names
            $bundleManEntry = $zip.Entries | Where-Object {
                $_.FullName -eq 'AppxBundleManifest.xml' -or
                $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml'
            } | Select-Object -First 1
            if ($bundleManEntry) {
                $rdr = New-Object System.IO.StreamReader($bundleManEntry.Open())
                $bundleXml = [xml]$rdr.ReadToEnd(); $rdr.Close()
                # Find first application package (not resource/scale)
                $pkgNode = $bundleXml.SelectNodes("//*[local-name()='Package']") |
                    Where-Object { $_.GetAttribute("Type") -eq "application" } |
                    Select-Object -First 1
                if ($pkgNode) {
                    $childName = $pkgNode.GetAttribute("FileName")
                    $childEntry = $zip.Entries | Where-Object { $_.Name -eq $childName } | Select-Object -First 1
                    if ($childEntry) {
                        # Open nested zip to get its AppxManifest.xml
                        $childStream = $childEntry.Open()
                        $childZip = [System.IO.Compression.ZipArchive]::new($childStream)
                        $manifestEntry = $childZip.Entries | Where-Object { $_.FullName -eq 'AppxManifest.xml' } | Select-Object -First 1
                        if ($manifestEntry) {
                            $rdr2 = New-Object System.IO.StreamReader($manifestEntry.Open())
                            $xml = [xml]$rdr2.ReadToEnd(); $rdr2.Close()
                            $childZip.Dispose(); $childStream.Dispose(); $zip.Dispose()
                            return (Test-ManifestNeedsElevation $xml)
                        }
                        $childZip.Dispose(); $childStream.Dispose()
                    }
                }
            }
        } else {
            $manifestEntry = $zip.Entries | Where-Object { $_.FullName -eq 'AppxManifest.xml' } | Select-Object -First 1
            if ($manifestEntry) {
                $rdr = New-Object System.IO.StreamReader($manifestEntry.Open())
                $xml = [xml]$rdr.ReadToEnd(); $rdr.Close()
                $zip.Dispose()
                return (Test-ManifestNeedsElevation $xml)
            }
        }
        $zip.Dispose()
    } catch {}
    return $false
}

function Test-ManifestNeedsElevation {
    param([xml]$xml)
    # Restricted capabilities that require system-level install
    $elevatedCaps = @('localSystemServices','packagedServices','backgroundMediaRecording',
                      'slapiQueryLicenseValue','unvirtualizedResources','modifiableApp')
    $capNodes = $xml.SelectNodes("//*[local-name()='Capability']")
    foreach ($cap in $capNodes) {
        $name = $cap.GetAttribute("Name")
        if ($elevatedCaps -contains $name) { return $true }
    }
    # Also check for system services
    $svcNodes = $xml.SelectNodes("//*[local-name()='Service']")
    if ($svcNodes.Count -gt 0) { return $true }
    return $false
}

function Test-BuildIncompatError {
    param([string]$ErrorMessage)
    if ($ErrorMessage -match '(?:HRESULT|0x)[\s:]*(?:0x)?([0-9A-Fa-f]{8})') {
        return ($script:BuildIncompatErrors -contains $matches[1].ToUpper())
    }
    return $false
}

# Parse main package candidates from Store HTML
function Get-MainCandidatesFromHtml {
    param([string]$Html, [string]$Arch)
    $depPat = 'VCLibs|NET\.Native|WinJS|UI\.Xaml|WinAppRuntime|WindowsAppRuntime'
    $links = [regex]::Matches($Html, '<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
    $candidates = @()
    foreach ($pass in 1,2) {
        foreach ($link in $links) {
            # Decode HTML entities (e.g. &#126; → ~) and clean tags
            $fn = ($link.Groups[2].Value -replace '<[^>]*>', '').Trim()
            $fn = [System.Web.HttpUtility]::HtmlDecode($fn)
            if ($fn -match 'BlockMap|\.eappx|\.emsix') { continue }
            if ($fn -notmatch '\.(appx|appxbundle|msix|msixbundle|exe|msi)$') { continue }
            $pkgB = ($fn -split '_')[0]
            if ($pkgB -match $depPat) { continue }
            # Pass 1: must contain the target arch OR neutral (case-insensitive)
            if ($pass -eq 1 -and $fn -notmatch "(?i)_${Arch}_" -and $fn -notmatch '(?i)_neutral_') { continue }
            $parts = $fn -split '_'; if ($parts.Count -lt 2) { continue }
            try {
                $v = [Version]$parts[1]; $isBundle = $fn -match '\.(appxbundle|msixbundle)$'
                $candidates += [PSCustomObject]@{
                    Version=$v; Link=$link; IsBundle=$isBundle; FileName=$fn; Url=$link.Groups[1].Value
                }
            } catch { continue }
        }
        if ($candidates.Count -gt 0) { break }
    }
    # Sort: bundles first, then version desc; deduplicate by filename (not just version)
    $candidates = @($candidates | Sort-Object @{E={$_.IsBundle}; Descending=$true}, @{E={$_.Version}; Descending=$true})
    $seen = @{}; $unique = @()
    foreach ($c in $candidates) {
        # Deduplicate by version string to keep best candidate per version
        $vk = $c.Version.ToString()
        if (-not $seen.ContainsKey($vk)) { $unique += $c; $seen[$vk] = $true }
    }
    return $unique
}

# Parse dep packages from Store HTML
function Get-DepPackagesFromHtml {
    param([string]$Html, [string]$Arch)
    $links = [regex]::Matches($Html, '<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
    $pkgs = @{}
    foreach ($link in $links) {
        $fn = [System.Web.HttpUtility]::HtmlDecode(($link.Groups[2].Value -replace '<[^>]*>','').Trim())
        if ($fn -match 'BlockMap|\.eappx|\.emsix') { continue }
        if ($fn -notmatch '\.(appx|msix)$') { continue }
        $parts = $fn -split '_'; if ($parts.Count -lt 2) { continue }
        try {
            $pkgName = $parts[0]; $pkgVer = [Version]$parts[1]
            if ([string]::IsNullOrWhiteSpace($pkgName)) { continue }
            $pkgArch = if ($fn -match "(?i)_${Arch}_") { $Arch }
                       elseif ($fn -match '(?i)_neutral_') { 'neutral' }
                       elseif ($fn -match '(?i)_x86_') { 'x86' } else { 'other' }
            if (-not $pkgs.ContainsKey($pkgName)) { $pkgs[$pkgName] = @() }
            $pkgs[$pkgName] += [PSCustomObject]@{ Url=$link.Groups[1].Value; Version=$pkgVer; Arch=$pkgArch; FileName=$fn }
        } catch {}
    }
    return $pkgs
}

function Apply-Lang {
    if (-not $form) { return }
    $form.Text                      = T 'AppTitle'
    $packageGroup.Text              = T 'GrpPackage'
    $archGroup.Text                 = (T 'GrpArch') -f $detectedArchName
    $ringGroup.Text                 = T 'GrpRing'
    $productIdLabel.Text            = T 'LblPasteUrl'
    # Update native cue banner on the textbox (matches placeholder to current language)
    if ($script:SetCueBanner -and $productIdTextBox) {
        # Strip trailing colon from "Paste Microsoft Store URL or Product ID:" for nicer inline hint
        $cueText = $productIdLabel.Text -replace ':\s*$',''
        try { & $script:SetCueBanner $productIdTextBox $cueText } catch {}
    }
    $fetchButton.Text               = T 'BtnFetch'
    $installedAppsButton.Text       = T 'BtnCheckInstalled'
    $selectAllButton.Text           = T 'BtnSelectAll'
    $deselectAllButton.Text         = T 'BtnDeselectAll'
    $downloadButton.Text            = T 'BtnDownload'
    $installButton.Text             = T 'BtnOpenFolder'
    $installAppsButton.Text         = T 'BtnInstallApps'
    if ($resetButton.Text -ne (T 'BtnCancelDownload') -and $resetButton.Text -ne (T 'BtnCancelling')) {
        $resetButton.Text           = T 'BtnReset'
    }
    if ($browsePkgButton) { $browsePkgButton.Text = T 'BtnBrowsePkg' }
    $langButton.Text                = T 'BtnLang'
    $listView.Columns[0].Text       = T 'ColPackage'
    $listView.Columns[1].Text       = T 'ColVersion'
    $listView.Columns[2].Text       = T 'ColSize'
    $listView.Columns[3].Text       = T 'ColStatus'
    $archX64.Text  = 'x64'; $archX86.Text = 'x86'
    $archArm64.Text = 'ARM64'; $archArm.Text = 'ARM'
    $ringRetail.Text = T 'RingRetail'
    $ringRP.Text     = T 'RingPreview'
    $ringWIF.Text    = T 'RingFast'
    $ringWIS.Text    = T 'RingSlow'
    # Context menu
    $ctxCopyName.Text    = T 'CtxCopyName'
    $ctxCopyVersion.Text = T 'CtxCopyVersion'
    $ctxCopyUrl.Text     = T 'CtxCopyUrl'
    $ctxCopyStoreId.Text = T 'CtxCopyStoreId'
    $ctxSelectVersion.Text = T 'CtxSelectVersion'
    $ctxFileInfo.Text    = T 'CtxFileInfo'
    $ctxOpenUrl.Text     = T 'CtxOpenUrl'
    $ctxOpenStore.Text   = T 'CtxOpenStore'
    $ctxSelectItem.Text  = T 'CtxSelectItem'
    if ($statusLabel.Text -eq 'Ready' -or $statusLabel.Text -eq 'Hazır') {
        $statusLabel.Text = T 'StatusReady'
    }
    # Reset button can be 'Reset', 'Cancel Download', or 'Cancelling...' — resize for any
    Update-ResetButtonWidth
}

# Auto-size the Reset button to its current text; anchored right, so it grows leftward.
# Called every time $resetButton.Text changes (Reset / Cancel Download / Cancelling...).
function Update-ResetButtonWidth {
    if (-not $resetButton) { return }
    try {
        $g = $resetButton.CreateGraphics()
        try {
            $sz = $g.MeasureString($resetButton.Text, $resetButton.Font)
        } finally { $g.Dispose() }
        # Padding: 24px horizontal breathing room, floor at 90, ceiling at 220
        $w = [int][Math]::Ceiling($sz.Width) + 24
        if ($w -lt 90)  { $w = 90 }
        if ($w -gt 220) { $w = 220 }
        # Preserve current right edge (button is right-anchored)
        $rightEdge = $resetButton.Left + $resetButton.Width
        $resetButton.Width = $w
        $resetButton.Left  = $rightEdge - $w
    } catch {}
    # Keep Browse Packages button parked just to the left of Reset with a 5px gap,
    # so "Cancel Download" / "Cancelling..." (wider) doesn't overlap it.
    if ($browsePkgButton -and $resetButton) {
        try { $browsePkgButton.Left = $resetButton.Left - $browsePkgButton.Width - 5 } catch {}
    }
}
# ────────────────────────────────────────────────────────────────────

try {
    # Unicode desteði için çýktý kodlamasýný ayarla
    $OutputEncoding = [System.Text.Encoding]::UTF8
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8

    # Güvenli yol belirleme
    $currentPath = [System.IO.Path]::GetDirectoryName([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)
    if (-not $currentPath) {
        $currentPath = [Environment]::CurrentDirectory
    }
    Set-Location -Path $currentPath -ErrorAction Stop
}
catch {
    # Hiçbir uyarý göstermeden çalýþmaya devam et
}

# Admin rights check
$isAdmin = ([Security.Principal.WindowsPrincipal] [Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    [System.Windows.Forms.MessageBox]::Show("This application requires administrator rights. Please run PowerShell as administrator.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    exit
}

# Load required assemblies
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Web
[System.Windows.Forms.Application]::EnableVisualStyles()

# DPI awareness setup
Add-Type @"
    using System;
    using System.Runtime.InteropServices;

    public class DPI {
        [DllImport("user32.dll")]
        public static extern int SetProcessDPIAware();

        public static void Enable() {
            SetProcessDPIAware();
        }
    }
"@
[DPI]::Enable()

# Utility Functions
function Initialize-WebRequestConfig {
    [System.Net.WebRequest]::DefaultWebProxy = [System.Net.WebRequest]::GetSystemWebProxy()
    [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $global:ProgressPreference = 'SilentlyContinue'
}

# Track the last download folder so Install can find it
$script:lastPackagePath = $null
# Track a temporary folder for drag-dropped packages
$script:droppedPackageFolder = $null

# Splash screen shown during fetch/download
$script:splashForm = $null
function Show-Splash {
    param([string]$Message = "")
    if ([string]::IsNullOrEmpty($Message)) { $Message = T 'MsgSplash' }
    if ($script:splashForm) { return }
    $sf = New-Object System.Windows.Forms.Form
    $sf.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
    $sf.StartPosition   = [System.Windows.Forms.FormStartPosition]::Manual
    $sf.Size            = New-Object System.Drawing.Size(340, 88)
    $sf.BackColor       = $form.BackColor
    $sf.TopMost         = $false
    $sf.ShowInTaskbar   = $false
    $ownerForm = if ($script:splashOwner) { $script:splashOwner } else { $form }
    $sf.Owner           = $ownerForm

    # Center over owner form
    $ownerRef2 = if ($script:splashOwner) { $script:splashOwner } else { $form }
    $fx = $ownerRef2.Location.X + [int](($ownerRef2.Width  - 340) / 2)
    $fy = $ownerRef2.Location.Y + [int](($ownerRef2.Height - 88)  / 2)
    $sf.Location = New-Object System.Drawing.Point($fx, $fy)

    $sf.Add_Paint({
        param($s2,$e2)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(100,100,100), 1)
        $e2.Graphics.DrawRectangle($pen, 0, 0, $sf.Width-1, $sf.Height-1)
        $pen.Dispose()
    })

    $title = New-Object System.Windows.Forms.Label
    $title.Text      = "Microsoft Store App Manager"
    $title.Font      = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $title.ForeColor = [System.Drawing.SystemColors]::ControlText
    $title.AutoSize  = $true
    $title.Location  = New-Object System.Drawing.Point(16, 12)
    $sf.Controls.Add($title)

    $script:splashMsg = New-Object System.Windows.Forms.Label
    $script:splashMsg.Text      = $Message
    $script:splashMsg.Font      = New-Object System.Drawing.Font("Segoe UI", 8)
    $script:splashMsg.ForeColor = [System.Drawing.SystemColors]::GrayText
    $script:splashMsg.AutoSize  = $false
    $script:splashMsg.Size      = New-Object System.Drawing.Size(308, 18)
    $script:splashMsg.Location  = New-Object System.Drawing.Point(16, 34)
    $sf.Controls.Add($script:splashMsg)

    $script:splashProg = New-Object System.Windows.Forms.ProgressBar
    $script:splashProg.Style    = [System.Windows.Forms.ProgressBarStyle]::Marquee
    $script:splashProg.MarqueeAnimationSpeed = 20
    $script:splashProg.SetBounds(16, 60, 308, 14)
    $sf.Controls.Add($script:splashProg)

    $script:splashForm = $sf
    $sf.Show()   # Owner already set via $sf.Owner above; do NOT pass $form here to avoid circular parenting exception
    [System.Windows.Forms.Application]::DoEvents()
}

function Update-Splash {
    param([string]$Message)
    if ($script:splashForm -and $script:splashMsg) {
        $script:splashMsg.Text = $Message
        [System.Windows.Forms.Application]::DoEvents()
    }
}

function Hide-Splash {
    if ($script:splashForm) {
        $script:splashForm.Close()
        $script:splashForm.Dispose()
        $script:splashForm = $null
    }
}

# Custom themed message box (replaces MessageBox::Show)
function Show-Toast {
    param(
        [string]$Message,
        [string]$Type = "Info"
    )
    # All sizes as explicit [int] to avoid PowerShell array arithmetic errors
    [int]$maxW    = 360
    [int]$tbH     = 30
    [int]$padV    = 14
    [int]$sepH    = 1
    [int]$btnRowH = 42

    # Measure text height
    $bmp  = New-Object System.Drawing.Bitmap(1, 1)
    $g    = [System.Drawing.Graphics]::FromImage($bmp)
    $font = New-Object System.Drawing.Font("Segoe UI", 9)
    $sz   = $g.MeasureString($Message, $font, [int]($maxW - 62))
    $g.Dispose(); $bmp.Dispose()
    [int]$msgH  = [Math]::Max(40, [int]$sz.Height + 10)
    [int]$contentY = $tbH + $sepH + $padV
    [int]$sepY     = $contentY + $msgH + $padV
    [int]$formH    = $sepY + $sepH + $btnRowH

    $toast = New-Object System.Windows.Forms.Form
    $toast.FormBorderStyle = "None"
    $toast.StartPosition   = "CenterScreen"
    $toast.TopMost         = $true
    $toast.BackColor       = [System.Drawing.SystemColors]::Control
    $toast.ShowInTaskbar   = $false
    $toast.Font            = $font
    $toast.KeyPreview      = $true
    $toast.Size            = New-Object System.Drawing.Size($maxW, $formH)

    # Outer border via Paint
    $toast.Add_Paint({
        param($s,$e)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(130,130,130), 1)
        $e.Graphics.DrawRectangle($pen, 0, 0, ($toast.Width - 1), ($toast.Height - 1))
        $pen.Dispose()
    })
    $toast.Add_KeyDown({
        param($s,$e)
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Return -or
            $e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) { $toast.Close() }
    })

    # Title bar panel
    $titleBar = New-Object System.Windows.Forms.Panel
    $titleBar.SetBounds(1, 1, ($maxW - 2), $tbH)
    $titleBar.BackColor = [System.Drawing.SystemColors]::Control
    $toast.Controls.Add($titleBar)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text      = T 'AppTitle'
    $lblTitle.AutoSize  = $true
    $lblTitle.BackColor = [System.Drawing.Color]::Transparent
    $lblTitle.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblTitle.Location  = New-Object System.Drawing.Point(10, 8)
    $titleBar.Controls.Add($lblTitle)

    $lblX = New-Object System.Windows.Forms.Label
    $lblX.Text      = "✕"
    $lblX.AutoSize  = $true
    $lblX.BackColor = [System.Drawing.Color]::Transparent
    $lblX.ForeColor = [System.Drawing.SystemColors]::GrayText
    $lblX.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $lblX.Location  = New-Object System.Drawing.Point(($maxW - 24), 8)
    $lblX.Add_MouseDown({ $toast.Close() })
    $titleBar.Controls.Add($lblX)

    # Separator under title bar
    $sep1 = New-Object System.Windows.Forms.Panel
    $sep1.SetBounds(1, $tbH, ($maxW - 2), $sepH)
    $sep1.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
    $toast.Controls.Add($sep1)

    # Icon
    $iconText  = switch ($Type) { "Error"{"✖"} "Warning"{"⚠"} default{"ℹ"} }
    $iconColor = switch ($Type) {
        "Error"   { [System.Drawing.Color]::FromArgb(180,30,30) }
        "Warning" { [System.Drawing.Color]::FromArgb(180,120,0) }
        default   { [System.Drawing.Color]::FromArgb(30,110,180) }
    }
    $lblIcon = New-Object System.Windows.Forms.Label
    $lblIcon.Text      = $iconText
    $lblIcon.Font      = New-Object System.Drawing.Font("Segoe UI", 14)
    $lblIcon.ForeColor = $iconColor
    $lblIcon.AutoSize  = $true
    $lblIcon.BackColor = [System.Drawing.Color]::Transparent
    $lblIcon.Location  = New-Object System.Drawing.Point(14, $contentY)
    $toast.Controls.Add($lblIcon)

    # Message
    $lblMsg = New-Object System.Windows.Forms.Label
    $lblMsg.Text      = $Message
    $lblMsg.BackColor = [System.Drawing.Color]::Transparent
    $lblMsg.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblMsg.SetBounds(48, ($contentY + 2), ($maxW - 62), $msgH)
    $toast.Controls.Add($lblMsg)

    # Separator above button
    $sep2 = New-Object System.Windows.Forms.Panel
    $sep2.SetBounds(1, $sepY, ($maxW - 2), $sepH)
    $sep2.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
    $toast.Controls.Add($sep2)

    # OK button
    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text         = T 'MsgOk'
    $btnOk.FlatStyle    = [System.Windows.Forms.FlatStyle]::Flat
    $btnOk.Cursor       = [System.Windows.Forms.Cursors]::Hand
    $btnOk.DialogResult = "OK"
    $btnOk.BackColor    = [System.Drawing.SystemColors]::Control
    $btnOk.SetBounds(($maxW - 92), ($sepY + 8), 80, 26)
    $toast.Controls.Add($btnOk)
    $toast.AcceptButton = $btnOk

    # Owner
    $ownerForm = if ($script:splashOwner -and $script:splashOwner.IsHandleCreated) { $script:splashOwner }
                 elseif ($script:mainForm -and $script:mainForm.IsHandleCreated)   { $script:mainForm }
                 else { $null }
    if ($ownerForm) {
        $toast.StartPosition = "CenterParent"
        $toast.ShowDialog($ownerForm) | Out-Null
    } else {
        $toast.ShowDialog() | Out-Null
    }
}

# Modern Dependency Confirmation Dialog
function Show-DependencyConfirm {
    param([string]$Message)
    $maxW = 480
    $tbH = 30
    $btnRowH = 46
    
    $bmp = New-Object System.Drawing.Bitmap(1, 1)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $font = New-Object System.Drawing.Font("Segoe UI", 9)
    $sz = $g.MeasureString($Message, $font, [int]($maxW - 40))
    $g.Dispose(); $bmp.Dispose()
    
    $msgH = [Math]::Max(60, [int]$sz.Height + 20)
    $formH = $tbH + $msgH + $btnRowH + 10

    $diag = New-Object System.Windows.Forms.Form
    $diag.FormBorderStyle = "None"; $diag.StartPosition = "CenterParent"
    $diag.Size = New-Object System.Drawing.Size($maxW, $formH)
    $diag.BackColor = [System.Drawing.SystemColors]::Control
    $diag.ShowInTaskbar = $false

    $diag.Add_Paint({
        param($s,$e)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(130,130,130), 1)
        $e.Graphics.DrawRectangle($pen, 0, 0, $diag.Width - 1, $diag.Height - 1)
        $pen.Dispose()
    })

    $titleBar = New-Object System.Windows.Forms.Panel
    $titleBar.SetBounds(1, 1, ($maxW - 2), $tbH)
    $titleBar.BackColor = [System.Drawing.SystemColors]::Control
    $diag.Controls.Add($titleBar)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = T 'StatusInstallDepMissing'; $lblTitle.AutoSize = $true
    $lblTitle.Location = New-Object System.Drawing.Point(10, 7)
    $titleBar.Controls.Add($lblTitle)

    $lblMsg = New-Object System.Windows.Forms.Label
    $lblMsg.Text = $Message; $lblMsg.SetBounds(15, ($tbH + 10), ($maxW - 30), $msgH)
    $diag.Controls.Add($lblMsg)

    $btnPanel = New-Object System.Windows.Forms.Panel
    $btnPanel.SetBounds(1, ($formH - $btnRowH), ($maxW - 2), $btnRowH)
    $diag.Controls.Add($btnPanel)

    $btnDownloadAll = New-Object System.Windows.Forms.Button
    $btnDownloadAll.Text = T 'BtnDownloadAll'
    $btnDownloadAll.DialogResult = "Retry"
    $btnDownloadAll.FlatStyle = "Flat"; $btnDownloadAll.SetBounds(15, 8, 120, 28)
    $btnDownloadAll.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnPanel.Controls.Add($btnDownloadAll)

    $btnYes = New-Object System.Windows.Forms.Button
    $btnYes.Text = T 'BtnYes'; $btnYes.DialogResult = "Yes"
    $btnYes.FlatStyle = "Flat"; $btnYes.SetBounds(($maxW - 190), 8, 85, 28)
    $btnYes.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnPanel.Controls.Add($btnYes)

    $btnNo = New-Object System.Windows.Forms.Button
    $btnNo.Text = T 'DlgCancel'; $btnNo.DialogResult = "No"
    $btnNo.FlatStyle = "Flat"; $btnNo.SetBounds(($maxW - 95), 8, 85, 28)
    $btnNo.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnPanel.Controls.Add($btnNo)

    $diag.AcceptButton = $btnYes; $diag.CancelButton = $btnNo
    $res = $diag.ShowDialog($script:mainForm)
    return $res
}

# Themed Yes/No confirmation dialog - matches Show-Toast style
# Returns [System.Windows.Forms.DialogResult]::Yes or ::No
function Show-ConfirmDialog {
    param(
        [string]$Message,
        [string]$Title,
        [string]$YesText = 'Evet',
        [string]$NoText  = 'Hayır',
        [System.Windows.Forms.Form]$Owner = $null,
        [string]$IconType = 'Warning'   # Info / Warning / Error
    )
    [int]$maxW    = 440
    [int]$tbH     = 30
    [int]$padV    = 14
    [int]$sepH    = 1
    [int]$btnRowH = 42

    $bmp = New-Object System.Drawing.Bitmap(1, 1)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $font = New-Object System.Drawing.Font("Segoe UI", 9)
    $sz = $g.MeasureString($Message, $font, [int]($maxW - 62))
    $g.Dispose(); $bmp.Dispose()
    [int]$msgH = [Math]::Max(40, [int]$sz.Height + 10)
    [int]$contentY = $tbH + $sepH + $padV
    [int]$sepY     = $contentY + $msgH + $padV
    [int]$formH    = $sepY + $sepH + $btnRowH

    $diag = New-Object System.Windows.Forms.Form
    $diag.FormBorderStyle = "None"
    $diag.StartPosition   = "CenterParent"
    $diag.BackColor       = [System.Drawing.SystemColors]::Control
    $diag.ShowInTaskbar   = $false
    $diag.Font            = $font
    $diag.KeyPreview      = $true
    $diag.Size            = New-Object System.Drawing.Size($maxW, $formH)

    $diag.Add_Paint({
        param($s,$e)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(130,130,130), 1)
        $e.Graphics.DrawRectangle($pen, 0, 0, ($diag.Width - 1), ($diag.Height - 1))
        $pen.Dispose()
    })
    $diag.Add_KeyDown({
        param($s,$e)
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) { $diag.DialogResult = "No"; $diag.Close() }
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Return) { $diag.DialogResult = "Yes"; $diag.Close() }
    })

    # Title bar
    $titleBar = New-Object System.Windows.Forms.Panel
    $titleBar.SetBounds(1, 1, ($maxW - 2), $tbH)
    $titleBar.BackColor = [System.Drawing.SystemColors]::Control
    $diag.Controls.Add($titleBar)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text      = if ($Title) { $Title } else { T 'AppTitle' }
    $lblTitle.AutoSize  = $true
    $lblTitle.BackColor = [System.Drawing.Color]::Transparent
    $lblTitle.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblTitle.Location  = New-Object System.Drawing.Point(10, 8)
    $titleBar.Controls.Add($lblTitle)

    $lblX = New-Object System.Windows.Forms.Label
    $lblX.Text      = "✕"
    $lblX.AutoSize  = $true
    $lblX.BackColor = [System.Drawing.Color]::Transparent
    $lblX.ForeColor = [System.Drawing.SystemColors]::GrayText
    $lblX.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $lblX.Location  = New-Object System.Drawing.Point(($maxW - 24), 8)
    $lblX.Add_MouseDown({ $diag.DialogResult = "No"; $diag.Close() })
    $titleBar.Controls.Add($lblX)

    # Separator under title bar
    $sep1 = New-Object System.Windows.Forms.Panel
    $sep1.SetBounds(1, $tbH, ($maxW - 2), $sepH)
    $sep1.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
    $diag.Controls.Add($sep1)

    # Icon (matches Show-Toast)
    $iconText  = switch ($IconType) { "Error"{"✖"} "Warning"{"⚠"} default{"ℹ"} }
    $iconColor = switch ($IconType) {
        "Error"   { [System.Drawing.Color]::FromArgb(180,30,30) }
        "Warning" { [System.Drawing.Color]::FromArgb(180,120,0) }
        default   { [System.Drawing.Color]::FromArgb(30,110,180) }
    }
    $lblIcon = New-Object System.Windows.Forms.Label
    $lblIcon.Text      = $iconText
    $lblIcon.Font      = New-Object System.Drawing.Font("Segoe UI", 14)
    $lblIcon.ForeColor = $iconColor
    $lblIcon.AutoSize  = $true
    $lblIcon.BackColor = [System.Drawing.Color]::Transparent
    $lblIcon.Location  = New-Object System.Drawing.Point(14, $contentY)
    $diag.Controls.Add($lblIcon)

    # Message
    $lblMsg = New-Object System.Windows.Forms.Label
    $lblMsg.Text      = $Message
    $lblMsg.BackColor = [System.Drawing.Color]::Transparent
    $lblMsg.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblMsg.SetBounds(48, ($contentY + 2), ($maxW - 62), $msgH)
    $diag.Controls.Add($lblMsg)

    # Separator above buttons
    $sep2 = New-Object System.Windows.Forms.Panel
    $sep2.SetBounds(1, $sepY, ($maxW - 2), $sepH)
    $sep2.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
    $diag.Controls.Add($sep2)

    # Button width sized to content - avoid text truncation
    [int]$btnH  = 26
    [int]$btnPadX = 18
    $bmp2 = New-Object System.Drawing.Bitmap(1,1); $g2 = [System.Drawing.Graphics]::FromImage($bmp2)
    $yesW = [int]($g2.MeasureString($YesText, $font).Width) + $btnPadX
    $noW  = [int]($g2.MeasureString($NoText,  $font).Width) + $btnPadX
    $g2.Dispose(); $bmp2.Dispose()
    if ($yesW -lt 80) { $yesW = 80 }
    if ($noW  -lt 80) { $noW  = 80 }
    [int]$btnY = $sepY + 8
    [int]$gapX = 8
    [int]$noX  = $maxW - 12 - $noW
    [int]$yesX = $noX - $gapX - $yesW

    $btnYes = New-Object System.Windows.Forms.Button
    $btnYes.Text         = $YesText
    $btnYes.FlatStyle    = [System.Windows.Forms.FlatStyle]::Flat
    $btnYes.Cursor       = [System.Windows.Forms.Cursors]::Hand
    $btnYes.DialogResult = "Yes"
    $btnYes.BackColor    = [System.Drawing.SystemColors]::Control
    $btnYes.SetBounds($yesX, $btnY, $yesW, $btnH)
    $diag.Controls.Add($btnYes)

    $btnNo = New-Object System.Windows.Forms.Button
    $btnNo.Text         = $NoText
    $btnNo.FlatStyle    = [System.Windows.Forms.FlatStyle]::Flat
    $btnNo.Cursor       = [System.Windows.Forms.Cursors]::Hand
    $btnNo.DialogResult = "No"
    $btnNo.BackColor    = [System.Drawing.SystemColors]::Control
    $btnNo.SetBounds($noX, $btnY, $noW, $btnH)
    $diag.Controls.Add($btnNo)

    $diag.AcceptButton = $btnNo; $diag.CancelButton = $btnNo  # default = No (safer for destructive ops)
    $ownerForm = if ($Owner) { $Owner } else { $script:mainForm }
    if ($ownerForm) { return $diag.ShowDialog($ownerForm) }
    else { return $diag.ShowDialog() }
}

# Themed single-button information dialog - matches Show-Toast style
# Types: 'Info' / 'Success' / 'Warning' / 'Error'
function Show-InfoDialog {
    param(
        [string]$Message,
        [string]$Title,
        [string]$Type = 'Info',
        [string]$OkText = 'Tamam',
        [System.Windows.Forms.Form]$Owner = $null
    )
    [int]$maxW    = 440
    [int]$tbH     = 30
    [int]$padV    = 14
    [int]$sepH    = 1
    [int]$btnRowH = 42

    $bmp = New-Object System.Drawing.Bitmap(1, 1)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $font = New-Object System.Drawing.Font("Segoe UI", 9)
    $sz = $g.MeasureString($Message, $font, [int]($maxW - 62))
    $g.Dispose(); $bmp.Dispose()
    [int]$msgH = [Math]::Max(40, [int]$sz.Height + 10)
    [int]$contentY = $tbH + $sepH + $padV
    [int]$sepY     = $contentY + $msgH + $padV
    [int]$formH    = $sepY + $sepH + $btnRowH

    $diag = New-Object System.Windows.Forms.Form
    $diag.FormBorderStyle = "None"
    $diag.StartPosition   = "CenterParent"
    $diag.BackColor       = [System.Drawing.SystemColors]::Control
    $diag.ShowInTaskbar   = $false
    $diag.Font            = $font
    $diag.KeyPreview      = $true
    $diag.Size            = New-Object System.Drawing.Size($maxW, $formH)

    $diag.Add_Paint({
        param($s,$e)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(130,130,130), 1)
        $e.Graphics.DrawRectangle($pen, 0, 0, ($diag.Width - 1), ($diag.Height - 1))
        $pen.Dispose()
    })
    $diag.Add_KeyDown({
        param($s,$e)
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Return -or
            $e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) { $diag.Close() }
    })

    # Title bar
    $titleBar = New-Object System.Windows.Forms.Panel
    $titleBar.SetBounds(1, 1, ($maxW - 2), $tbH)
    $titleBar.BackColor = [System.Drawing.SystemColors]::Control
    $diag.Controls.Add($titleBar)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text      = if ($Title) { $Title } else { T 'AppTitle' }
    $lblTitle.AutoSize  = $true
    $lblTitle.BackColor = [System.Drawing.Color]::Transparent
    $lblTitle.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblTitle.Location  = New-Object System.Drawing.Point(10, 8)
    $titleBar.Controls.Add($lblTitle)

    $lblX = New-Object System.Windows.Forms.Label
    $lblX.Text      = "✕"
    $lblX.AutoSize  = $true
    $lblX.BackColor = [System.Drawing.Color]::Transparent
    $lblX.ForeColor = [System.Drawing.SystemColors]::GrayText
    $lblX.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $lblX.Location  = New-Object System.Drawing.Point(($maxW - 24), 8)
    $lblX.Add_MouseDown({ $diag.Close() })
    $titleBar.Controls.Add($lblX)

    # Separator under title bar
    $sep1 = New-Object System.Windows.Forms.Panel
    $sep1.SetBounds(1, $tbH, ($maxW - 2), $sepH)
    $sep1.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
    $diag.Controls.Add($sep1)

    # Icon
    $iconText  = switch ($Type) { "Error"{"✖"} "Warning"{"⚠"} "Success"{"✔"} default{"ℹ"} }
    $iconColor = switch ($Type) {
        "Error"   { [System.Drawing.Color]::FromArgb(180,30,30) }
        "Warning" { [System.Drawing.Color]::FromArgb(180,120,0) }
        "Success" { [System.Drawing.Color]::FromArgb(0,120,50) }
        default   { [System.Drawing.Color]::FromArgb(30,110,180) }
    }
    $lblIcon = New-Object System.Windows.Forms.Label
    $lblIcon.Text      = $iconText
    $lblIcon.Font      = New-Object System.Drawing.Font("Segoe UI", 14)
    $lblIcon.ForeColor = $iconColor
    $lblIcon.AutoSize  = $true
    $lblIcon.BackColor = [System.Drawing.Color]::Transparent
    $lblIcon.Location  = New-Object System.Drawing.Point(14, $contentY)
    $diag.Controls.Add($lblIcon)

    # Message
    $lblMsg = New-Object System.Windows.Forms.Label
    $lblMsg.Text      = $Message
    $lblMsg.BackColor = [System.Drawing.Color]::Transparent
    $lblMsg.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblMsg.SetBounds(48, ($contentY + 2), ($maxW - 62), $msgH)
    $diag.Controls.Add($lblMsg)

    # Separator above buttons
    $sep2 = New-Object System.Windows.Forms.Panel
    $sep2.SetBounds(1, $sepY, ($maxW - 2), $sepH)
    $sep2.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
    $diag.Controls.Add($sep2)

    # OK button (auto-sized to content)
    [int]$btnH = 26
    $bmp2 = New-Object System.Drawing.Bitmap(1,1); $g2 = [System.Drawing.Graphics]::FromImage($bmp2)
    [int]$okW = [int]($g2.MeasureString($OkText, $font).Width) + 24
    $g2.Dispose(); $bmp2.Dispose()
    if ($okW -lt 80) { $okW = 80 }

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text         = $OkText
    $btnOk.FlatStyle    = [System.Windows.Forms.FlatStyle]::Flat
    $btnOk.Cursor       = [System.Windows.Forms.Cursors]::Hand
    $btnOk.DialogResult = "OK"
    $btnOk.BackColor    = [System.Drawing.SystemColors]::Control
    $btnOk.SetBounds(($maxW - $okW - 12), ($sepY + 8), $okW, $btnH)
    $diag.Controls.Add($btnOk)
    $diag.AcceptButton = $btnOk

    $ownerForm = if ($Owner) { $Owner } else { $script:mainForm }
    if ($ownerForm) { [void]$diag.ShowDialog($ownerForm) }
    else { [void]$diag.ShowDialog() }
}

# Helper to update ListView status color
function Update-ListViewStatus {
    param($Item, [string]$Status, [string]$Type = "Info")
    if (-not $Item) { return }
    $Item.UseItemStyleForSubItems = $false
    
    # Tüm sütunların ana öğenin arka plan rengini devralmasını sağla
    foreach ($subItem in $Item.SubItems) {
        $subItem.BackColor = $Item.BackColor
    }

    # Clean status from existing icons to prevent duplicates
    $cleanStatus = $Status -replace '^[✔✘⚠]\s+', ''
    
    $icon = switch ($Type) {
        "Success" { "✔ " }
        "Error"   { "✘ " }
        "Skip"    { "⚠ " }
        default   { "" }
    }

    $Item.SubItems[3].Text = "$icon$cleanStatus"
    $color = switch ($Type) {
        "Success" { [System.Drawing.Color]::FromArgb(0, 100, 0) }
        "Error"   { [System.Drawing.Color]::FromArgb(255, 0, 0) }
        "Skip"    { [System.Drawing.Color]::Gray }
        default   { [System.Drawing.SystemColors]::WindowText }
    }
    $Item.SubItems[3].ForeColor = $color
}

# Lock/Unlock UI during fetch or download
function Set-UIBusy {
    param([bool]$Busy, [string]$Msg = "", [switch]$NoSplash)
    if ($Busy -and -not $NoSplash) { Show-Splash -Message $(if ($Msg) { $Msg } else { T 'MsgSplash' }) }
    elseif (-not $Busy)            { Hide-Splash }
    $fetchButton.Enabled        = -not $Busy
    $installedAppsButton.Enabled = -not $Busy
    $packageCombo.Enabled       = -not $Busy
    $productIdTextBox.Enabled   = -not $Busy
    $archX64.Enabled            = -not $Busy
    $archX86.Enabled            = -not $Busy
    $archArm64.Enabled          = -not $Busy
    $archArm.Enabled            = -not $Busy
    $ringRetail.Enabled         = -not $Busy
    $ringRP.Enabled             = -not $Busy
    $ringWIF.Enabled            = -not $Busy
    $ringWIS.Enabled            = -not $Busy
    $selectAllButton.Enabled    = -not $Busy
    $deselectAllButton.Enabled  = -not $Busy
    if ($Busy) {
        $resetButton.Text    = T 'BtnCancelDownload'
        $resetButton.Enabled = $true
        $script:cancelDownload = $false
    } else {
        $resetButton.Text    = T 'BtnReset'
        $resetButton.Enabled = $true
        $script:cancelDownload = $false
    }
    Update-ResetButtonWidth
    if (-not $Busy) {
        # Re-evaluate download button state when unlocking
        $downloadButton.Enabled = ($listView.CheckedItems.Count -gt 0)
    } else {
        $downloadButton.Enabled = $false
    }
    [System.Windows.Forms.Application]::DoEvents()
}

function Get-StorePackages {
    param (
        [string]$url,
        [string]$type,
        [string]$ring = "Retail",
        [string]$lang = "en-US"
    )

    try {
        $URI = "https://store.rg-adguard.net/api/GetFiles"
        
        $ringValue = switch ($ring) {
            "Retail" { "Retail" }
            "RP" { "RP" }
            "WIF" { "WIF" }
            "WIS" { "WIS" }
            default { "Retail" }
        }
        
        $myParameters = if ($type -eq "url") {
            "type=url&url=$([System.Web.HttpUtility]::UrlEncode($url))&ring=$ringValue&lang=$lang"
        } else {
            "type=PackageFamilyName&url=$([System.Web.HttpUtility]::UrlEncode($url))&ring=$ringValue&lang=$lang"
        }

        $bodyBytes = [System.Text.Encoding]::UTF8.GetBytes($myParameters)

        $request = [System.Net.HttpWebRequest]::Create($URI)
        $request.Method = "POST"
        $request.ContentType = "application/x-www-form-urlencoded"
        $request.ContentLength = $bodyBytes.Length
        $request.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
        $request.Referer = "https://store.rg-adguard.net/"
        $request.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
        $request.Headers.Add("Accept-Language", "en-US,en;q=0.5")
        $request.Timeout = 60000

        $requestStream = $request.GetRequestStream()
        $requestStream.Write($bodyBytes, 0, $bodyBytes.Length)
        $requestStream.Close()

        $response = $request.GetResponse()
        $reader = New-Object System.IO.StreamReader($response.GetResponseStream(), [System.Text.Encoding]::UTF8)
        $result = $reader.ReadToEnd()
        $reader.Close()
        $response.Close()

        return $result
    }
    catch {
        throw "Failed to fetch packages: $($_.Exception.Message)"
    }
}

function Get-RemoteFileSize {
    param ([string]$url)
    try {
        $req = [System.Net.HttpWebRequest]::Create($url)
        $req.Method = "HEAD"
        $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
        $req.Timeout = 60000
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
        $resp = $req.GetResponse()
        $size = $resp.ContentLength
        $resp.Close()
        return $size
    }
    catch { return 0 }
}

function Get-PackageManifestInfo {
    param(
        [Parameter(Mandatory=$true)]
        [System.IO.FileInfo]$PackageFile
    )
    
    $result = @{
        Architecture = "Unknown"
        MinOSVersion = "Unknown"
        Files = @()
        BlockMapInfo = @()
        PackageName = $PackageFile.Name
        Dependencies = @()       # list of PSCustomObject { Name, Publisher, MinVersion }
        Identity     = $null     # PSCustomObject { Name, Publisher, Version, Arch }
    }

    if ($PackageFile.Extension -notmatch 'appx|msix|bundle') { return $result }
    try {
        $tempDir = Join-Path $env:TEMP "AppxTemp"
        if (-not (Test-Path $tempDir)) { New-Item -ItemType Directory -Path $tempDir -Force | Out-Null }
        
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        
        if (-not $PackageFile.Exists) {
            Write-Warning "Package file not found: $($PackageFile.FullName)"
            return $result
        }

        $zip = [System.IO.Compression.ZipFile]::OpenRead($PackageFile.FullName)
        
        $manifestEntry = $zip.Entries | Where-Object { 
            $_.FullName -eq 'AppxManifest.xml' -or 
            $_.FullName -eq 'AppxBundleManifest.xml' -or
            $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml' 
        }
        
        if ($manifestEntry) {
            $tempManifest = Join-Path $tempDir "AppxManifest.xml"
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($manifestEntry, $tempManifest, $true)
            
            $manifestContent = [xml](Get-Content $tempManifest)
            
            $result.Architecture = if ($manifestContent.Package.Identity.ProcessorArchitecture) {
                $manifestContent.Package.Identity.ProcessorArchitecture
            } elseif ($manifestContent.Bundle.Packages.Package[0].Architecture) {
                $manifestContent.Bundle.Packages.Package[0].Architecture
            } else {
                "Unknown"
            }
            
            $ns = New-Object System.Xml.XmlNamespaceManager($manifestContent.NameTable)
            $ns.AddNamespace("b4", "http://schemas.microsoft.com/appx/2018/bundle")
            $ns.AddNamespace("b5", "http://schemas.microsoft.com/appx/2019/bundle")
            $targetDevice = $manifestContent.SelectSingleNode("//b4:TargetDeviceFamily", $ns)
            if (-not $targetDevice) { $targetDevice = $manifestContent.SelectSingleNode("//b5:TargetDeviceFamily", $ns) }
            if (-not $targetDevice) { $targetDevice = $manifestContent.SelectSingleNode("//*[local-name()='TargetDeviceFamily']") }
            $result.MinOSVersion = if ($targetDevice) { $targetDevice.GetAttribute("MinVersion") } else { "Unknown" }

            # ─── Identity info (Name, Publisher, Version, Arch) ─────────
            $idNode = $manifestContent.SelectSingleNode("//*[local-name()='Identity']")
            if ($idNode) {
                $result.Identity = [PSCustomObject]@{
                    Name       = $idNode.GetAttribute("Name")
                    Publisher  = $idNode.GetAttribute("Publisher")
                    Version    = $idNode.GetAttribute("Version")
                    Arch       = $idNode.GetAttribute("ProcessorArchitecture")
                }
            }

            # ─── Dependencies: <PackageDependency Name=.. MinVersion=.. Publisher=..> ──
            # Look both inside <Dependencies> (regular package) and inside each bundle Package
            $depNodes = $manifestContent.SelectNodes("//*[local-name()='PackageDependency']")
            if ($depNodes -and $depNodes.Count -gt 0) {
                $seen = @{}
                foreach ($dn in $depNodes) {
                    $dName = $dn.GetAttribute("Name")
                    $dMinV = $dn.GetAttribute("MinVersion")
                    $dPub  = $dn.GetAttribute("Publisher")
                    if (-not $dName) { continue }
                    $key = "$dName|$dMinV"
                    if ($seen.ContainsKey($key)) { continue }
                    $seen[$key] = $true
                    $result.Dependencies += [PSCustomObject]@{
                        Name       = $dName
                        MinVersion = $dMinV
                        Publisher  = $dPub
                    }
                }
            }
        }

        $blockMapEntry = $zip.Entries | Where-Object { $_.Name -eq 'AppxBlockMap.xml' }
        if ($blockMapEntry) {
            $tempBlockMap = Join-Path $tempDir "AppxBlockMap.xml"
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($blockMapEntry, $tempBlockMap, $true)
            
            $blockMapContent = [xml](Get-Content $tempBlockMap)
            $result.BlockMapInfo = $blockMapContent.BlockMap.File | ForEach-Object {
                [PSCustomObject]@{
                    FileName = $_.Name
                    Size = [int]$_.Size
                    Blocks = $_.Block.Count
                    FirstBlockHash = $_.Block[0].Hash
                }
            }
        }

        if ($result.BlockMapInfo.Count -eq 0) {
            $result.Files = $zip.Entries | Where-Object { 
                $_.FullName -ne 'AppxManifest.xml' -and 
                $_.FullName -ne 'AppxBlockMap.xml' -and
                $_.FullName -notlike 'AppxMetadata*'
            } | ForEach-Object {
                [PSCustomObject]@{
                    FileName = $_.FullName
                    Size = $_.Length
                    CompressedSize = $_.CompressedLength
                }
            }
        }
    }
    catch {
        Write-Warning ("Error reading package info: {0}" -f $_)
    }
    finally {
        if ($zip) { $zip.Dispose() }
        Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    return $result
}

function Check-Dependencies {
    param ($dependencies)
    $missingDependencies = [System.Collections.ArrayList]@()
    foreach ($dep in $dependencies) {
        $installedPackages = Get-AppxPackage -Name $dep.Name
        $isInstalled = $false
        foreach ($pkg in $installedPackages) {
            if ([version]$pkg.Version -ge [version]$dep.MinVersion) {
                $isInstalled = $true
                break
            }
        }
        if (-not $isInstalled) {
            [void]$missingDependencies.Add("$($dep.Name) (Minimum Version: $($dep.MinVersion))")
        }
    }
    return $missingDependencies
}

# Embedded TrustedInstaller elevation - runs $Command as NT AUTHORITY\SYSTEM/TrustedInstaller
# ═══════════════════════════════════════════════════════════════════════════
# HARDENED INSTALL ENGINE — inspired by Harden-Windows-Security AppControlManager
# Uses Windows.Management.Deployment.PackageManager (WinRT COM) directly
# instead of PowerShell cmdlets for faster, deterministic install with real progress
# ═══════════════════════════════════════════════════════════════════════════

# One-time loader for the WinRT types we need (idempotent - safe to call many times)
function Initialize-DeploymentApi {
    if ($script:DeploymentApiReady) { return $true }
    try {
        # Load Windows.Management.Deployment (WinRT)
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

# Waits for an IAsyncOperationWithProgress to complete, streaming progress to the UI.
# Returns the DeploymentResult on success, throws on failure.
function Wait-DeploymentOperation {
    param(
        $Operation,      # IAsyncOperationWithProgress<DeploymentResult,DeploymentProgress>
        [string]$PkgName,
        $ListItem
    )
    # AsyncStatus enum values: Started=0, Completed=1, Canceled=2, Error=3
    $lastPct = -1
    while ($Operation.Status -eq 0) {
        Start-Sleep -Milliseconds 150
        [System.Windows.Forms.Application]::DoEvents()
        # Progress is not always available; guard it
        try {
            $prog = $Operation.Progress
            if ($prog -and $prog.percentage) {
                $pct = [int]$prog.percentage
                if ($pct -ne $lastPct) {
                    $lastPct = $pct
                    if ($ListItem -and $statusLabel) {
                        $statusLabel.Text = (T 'StatusDeployComProgress') -f $PkgName, $pct
                    }
                }
            }
        } catch {}
    }
    switch ($Operation.Status) {
        1 { return $Operation.GetResults() }  # Completed
        2 { throw "Deployment cancelled" }     # Canceled
        3 {                                    # Error
            $res = $null
            try { $res = $Operation.GetResults() } catch {}
            $errTxt = if ($res -and $res.ErrorText) { $res.ErrorText } else { "Deployment error" }
            $hr     = if ($Operation.ErrorCode) { '0x{0:X8}' -f $Operation.ErrorCode.HResult } else { "" }
            throw "$errTxt $hr".Trim()
        }
        default { throw "Unknown deployment status: $($Operation.Status)" }
    }
}

# Primary install strategy: uses WinRT PackageManager directly.
# Mirrors AppControlManager's approach:  DeferRegistrationWhenPackagesAreInUse + ForceUpdateFromAnyVersion
function Invoke-ComDeployInstall {
    param(
        [string]$PackagePath,
        [string[]]$DependencyPaths = @(),
        [bool]$AllUsers = $true,
        $ListItem = $null
    )
    $result = [PSCustomObject]@{ Success=$false; Reason=""; Method="ComApi" }

    if (-not (Initialize-DeploymentApi)) {
        $result.Reason = "WinRT Deployment API not available on this system"
        return $result
    }

    try {
        $pm = New-Object Windows.Management.Deployment.PackageManager
        $opts = New-Object Windows.Management.Deployment.AddPackageOptions

        # These two flags are the key hardening:
        #   DeferRegistrationWhenPackagesAreInUse -> updates never get blocked by a running process
        #   ForceUpdateFromAnyVersion             -> bypasses the "higher version installed" block (0x80073D06)
        try { $opts.DeferRegistrationWhenPackagesAreInUse = $true } catch {}
        try { $opts.ForceUpdateFromAnyVersion = $true } catch {}
        try { $opts.ForceAppShutdown = $true } catch {}

        # Attach dependencies, if any
        if ($DependencyPaths.Count -gt 0) {
            foreach ($dp in $DependencyPaths) {
                try {
                    $dpUri = New-Object Windows.Foundation.Uri $dp
                    $opts.DependencyPackageUris.Add($dpUri)
                } catch {}
            }
        }

        $pkgUri = New-Object Windows.Foundation.Uri $PackagePath
        $op = $pm.AddPackageByUriAsync($pkgUri, $opts)

        $pkgName = [System.IO.Path]::GetFileName($PackagePath)
        $depResult = Wait-DeploymentOperation -Operation $op -PkgName $pkgName -ListItem $ListItem

        $result.Success = $true
        $result.Reason  = T 'StatusOkViaCom'
        return $result
    } catch {
        $result.Reason = $_.Exception.Message
        return $result
    }
}

# Checks if an MSIX/APPX package has any embedded signature (Authenticode).
# Unsigned packages cannot be installed without either dev mode or a trusted root cert.
function Test-PackageIsSigned {
    param([string]$FilePath)
    if ($FilePath -notmatch '\.(appx|msix|appxbundle|msixbundle)$') { return $true }  # n/a
    try {
        $sig = Get-AuthenticodeSignature -FilePath $FilePath -ErrorAction Stop
        return ($sig.Status -ne [System.Management.Automation.SignatureStatus]::NotSigned)
    } catch { return $true }  # if we can't tell, assume signed and let install try
}

# Generates a self-signed cert, signs the package with it, and trusts the public key.
# Returns $true on success. Fails gracefully so the caller can fall through to other strategies.
# NOTE: This requires SignTool.exe (part of Windows SDK). If absent, returns $false with a reason.
function Install-PackageWithSelfSignedCert {
    param(
        [string]$PackagePath,
        [string[]]$DependencyPaths = @(),
        $ListItem = $null
    )
    $result = [PSCustomObject]@{ Success=$false; Reason=""; Method="ComApiSigned" }

    # Locate signtool.exe — required for signing MSIX packages
    $signTool = $null
    $candidates = @(
        "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\signtool.exe",
        "${env:ProgramFiles}\Windows Kits\10\bin\*\x64\signtool.exe",
        "${env:ProgramFiles(x86)}\Windows Kits\10\App Certification Kit\signtool.exe"
    )
    foreach ($c in $candidates) {
        $found = Get-ChildItem -Path $c -ErrorAction SilentlyContinue | Sort-Object -Property FullName -Descending | Select-Object -First 1
        if ($found) { $signTool = $found.FullName; break }
    }
    if (-not $signTool) {
        $result.Reason = "SignTool.exe not found (Windows SDK not installed)"
        return $result
    }

    # Derive a subject name from the package's manifest Publisher if possible,
    # otherwise use a generic name.
    $subjectCN = "CN=MSAppManager-SelfSigned-$(Get-Date -Format 'yyyyMMddHHmmss')"
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $zip = [System.IO.Compression.ZipFile]::OpenRead($PackagePath)
        $mEntry = $zip.Entries | Where-Object {
            $_.FullName -eq 'AppxBundleManifest.xml' -or
            $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml' -or
            $_.FullName -eq 'AppxManifest.xml'
        } | Select-Object -First 1
        if ($mEntry) {
            $rdr = New-Object System.IO.StreamReader($mEntry.Open())
            $xml = [xml]$rdr.ReadToEnd(); $rdr.Close()
            $idNode = $xml.SelectSingleNode("//*[local-name()='Identity']")
            if ($idNode) {
                $pub = $idNode.GetAttribute("Publisher")
                if ($pub) { $subjectCN = $pub }
            }
        }
        $zip.Dispose()
    } catch {}

    $pfxPath = Join-Path $env:TEMP "MSAppMgr_$([guid]::NewGuid().ToString('N')).pfx"
    $cerPath = [System.IO.Path]::ChangeExtension($pfxPath, '.cer')
    $pfxPwd  = [guid]::NewGuid().ToString('N')
    $cert = $null

    try {
        # 1) Generate self-signed cert (SHA256, 4096-bit, 100 years — mirrors reference)
        $cert = New-SelfSignedCertificate `
            -Type CodeSigningCert `
            -Subject $subjectCN `
            -KeyAlgorithm RSA `
            -KeyLength 4096 `
            -HashAlgorithm SHA256 `
            -KeyExportPolicy Exportable `
            -NotAfter (Get-Date).AddYears(100) `
            -CertStoreLocation "Cert:\CurrentUser\My" `
            -FriendlyName "MS App Manager Self-Signed" `
            -ErrorAction Stop

        # 2) Export to PFX for signtool, and .cer (public only) for trust store
        $securePwd = ConvertTo-SecureString -String $pfxPwd -Force -AsPlainText
        Export-PfxCertificate -Cert $cert -FilePath $pfxPath -Password $securePwd -ErrorAction Stop | Out-Null
        Export-Certificate   -Cert $cert -FilePath $cerPath -ErrorAction Stop | Out-Null

        # 3) Trust the PUBLIC key by placing it in LocalMachine\Root (needed for deployment to accept it)
        $rootStore = New-Object System.Security.Cryptography.X509Certificates.X509Store('Root','LocalMachine')
        $rootStore.Open('ReadWrite')
        $publicOnly = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 $cerPath
        $rootStore.Add($publicOnly)
        $rootStore.Close()

        # 4) Sign the package with signtool
        $stArgs = @('sign','/fd','SHA256','/a','/f', "`"$pfxPath`"", '/p', $pfxPwd, "`"$PackagePath`"")
        $p = Start-Process -FilePath $signTool -ArgumentList $stArgs -WindowStyle Hidden -Wait -PassThru
        if ($p.ExitCode -ne 0) {
            $result.Reason = "SignTool failed with exit code $($p.ExitCode)"
            return $result
        }

        if ($statusLabel) { $statusLabel.Text = T 'StatusSigningDone'; [System.Windows.Forms.Application]::DoEvents() }

        # 5) Now try deployment again via the COM API
        $inner = Invoke-ComDeployInstall -PackagePath $PackagePath -DependencyPaths $DependencyPaths -ListItem $ListItem
        if ($inner.Success) {
            $result.Success = $true
            $result.Reason  = T 'StatusOkViaComSigned'
        } else {
            $result.Reason = $inner.Reason
        }
        return $result
    } catch {
        $result.Reason = $_.Exception.Message
        return $result
    } finally {
        # ALWAYS remove the private key from the user's store — we only ever want the public
        # cert in the root store, never the private half. This matches the reference behaviour.
        if ($cert) {
            try {
                $myStore = New-Object System.Security.Cryptography.X509Certificates.X509Store('My','CurrentUser')
                $myStore.Open('ReadWrite')
                $myStore.Remove($cert)
                $myStore.Close()
            } catch {}
        }
        # Clean up temp files
        Remove-Item $pfxPath -Force -ErrorAction SilentlyContinue
        Remove-Item $cerPath -Force -ErrorAction SilentlyContinue
    }
}

function Invoke-AsTrustedInstaller {
    param([string]$Command)
    try {
        $sid  = ((whoami /user) -split ' ')[-1]
        $id   = "StoreManager"
        $key  = "Registry::HKEY_USERS\$sid\Volatile Environment"
        $doneFlag = "$env:TEMP\TI_Done_$([guid]::NewGuid().ToString('N')).flag"

        # Self-contained payload that runs under TI context
        $payload = @"
`$ErrorActionPreference = 'SilentlyContinue'
`$logFile = "`$env:TEMP\TI_StoreInstall.log"

`$DM = [AppDomain]::CurrentDomain."DefineDynamicAssembly"(1,1)."DefineDynamicModule"(1)
`$D = @(); 0..5 | ForEach-Object { `$D += `$DM."DefineType"("M`$_", 1179913, [ValueType]) }
`$I = [int32]; `$P = `$I.module.gettype("System.IntPtr"); `$U = [uintptr]
`$D += `$U; 4..6 | ForEach-Object { `$D += `$D[`$_]."MakeByRefType"() }
`$M = `$I.module.gettype("System.Runtime.InteropServices.Marshal")
`$Z = [uintptr]::size; `$S = [string]
`$F = "kernel","advapi","advapi",(`$S,`$S,`$I,`$I,`$I,`$I,`$I,`$S,`$D[7],`$D[8]),(`$U,`$S,`$I,`$I,`$D[9]),(`$U,`$S,`$I,`$I,[byte[]],`$I)
0..2 | ForEach-Object { `$9 = `$D[0]."DefinePInvokeMethod"(("CreateProcess","RegOpenKeyEx","RegSetValueEx")[`$_], `$F[`$_]+'32', 8214, 1, `$S, `$F[`$_+3], 1, 4) }
`$DF = 0,(`$P,`$I,`$P),(`$I,`$I,`$I,`$I,`$P,`$D[1]),(`$I,`$S,`$S,`$S,`$I,`$I,`$I,`$I,`$I,`$I,`$I,`$I,[int16],[int16],`$P,`$P,`$P,`$P),(`$D[3],`$P),(`$P,`$P,`$I,`$I)
1..5 | ForEach-Object { `$k=`$_; `$n=1; `$DF[`$_] | ForEach-Object { `$9=`$D[`$k]."DefineField"('f'+`$n++,`$_,6) } }
`$T = @(); 0..5 | ForEach-Object { `$T += `$D[`$_]."CreateType"() }
0..5 | ForEach-Object { New-Variable -Name "A`$_" -Value ([Activator]::CreateInstance(`$T[`$_])) -Force }
function FF (`$1,`$2) { `$T[0]."GetMethod"(`$1).invoke(0,`$2) }
function M  (`$1,`$2,`$3) { `$M."GetMethod"(`$1,[type[]]`$2).invoke(0,`$3) }

`$ti = (whoami /groups) -like "*1-16-16384*"
if (`$ti) {
    # Already TI - run the install command directly
    try {
        `$env:A = ''
        `$PRIV = [uri].module.gettype("System.Diagnostics.Process")."GetMethods"(42) | Where-Object { `$_.Name -eq "SetPrivilege" }
        "SeSecurityPrivilege","SeTakeOwnershipPrivilege","SeBackupPrivilege","SeRestorePrivilege" | ForEach-Object { `$PRIV.Invoke(0,@("`$_",2)) }
        Invoke-Expression '$($Command -replace "'","''")'
        "SUCCESS" | Out-File '$doneFlag' -Encoding ASCII -Force
    } catch { "FAIL:`$(`$_.Exception.Message)" | Out-File '$doneFlag' -Encoding ASCII -Force }
} else {
    # Not TI yet — get TrustedInstaller token via CreateProcess trick
    `$g = 0
    "TrustedInstaller","lsass" | ForEach-Object {
        if (!`$g) {
            Start-Process net -ArgumentList "start `$_" -WindowStyle Hidden -Wait -ErrorAction SilentlyContinue
            Start-Sleep -Milliseconds 1500
            `$g = @(Get-Process -Name `$_ -ErrorAction SilentlyContinue)[0]
        }
    }
    if (!`$g) { "FAIL:Could not get TI process" | Out-File '$doneFlag' -Encoding ASCII -Force; exit }

    `$H = @()
    `$Z,(4*`$Z+16) | ForEach-Object { `$H += M "AllocHGlobal" `$I `$_ }
    M "WriteIntPtr" (`$P,`$P) (`$H[0], `$g.Handle)
    `$A1.f1=131072; `$A1.f2=`$Z; `$A1.f3=`$H[0]
    `$A2.f1=`$A2.f2=`$A2.f3=`$A2.f4=1; `$A2.f6=`$A1
    `$A3.f1=10*`$Z+32; `$A4.f1=`$A3; `$A4.f2=`$H[1]
    M "StructureToPtr" (`$D[2],`$P,[boolean]) ((`$A2 -as `$D[2]),`$A4.f2,`$false)
    `$w = 0x0E080600
    `$arg4 = `$A4 -as `$D[4]; `$arg5 = `$A5 -as `$D[5]
    `$out = @(`$null,"powershell -WindowStyle Hidden -nop -c iex `$env:A",0,0,0,`$w,0,`$null,`$arg4,`$arg5)
    FF "CreateProcess" `$out
    Start-Sleep -Milliseconds 2000
}
"@

        # Store payload in volatile registry, launch via RunAs (triggers UAC once)
        if (-not (Test-Path -LiteralPath $key)) {
            New-Item -Path "Registry::HKEY_USERS\$sid" -Name "Volatile Environment" -Force | Out-Null
        }
        $a1 = "`$id='$id';`$key='$key';"
        Set-ItemProperty $key $id ($a1, $payload) -Type 7 -Force
        $arg = "$a1 `$env:A=(Get-ItemProperty '$key').'$id' -join ''; Remove-ItemProperty '$key' '$id' -Force; iex `$env:A"
        Start-Process powershell -WindowStyle Hidden -ArgumentList "-NoProfile -Command `"$arg`"" -Verb RunAs

        # Wait for done flag (max 60s)
        $waited = 0
        while (-not (Test-Path $doneFlag) -and $waited -lt 60) {
            Start-Sleep -Milliseconds 500; $waited += 0.5
            [System.Windows.Forms.Application]::DoEvents()
        }
        if (Test-Path $doneFlag) {
            $result = Get-Content $doneFlag -Raw
            Remove-Item $doneFlag -Force -ErrorAction SilentlyContinue
            return ($result -match '^SUCCESS')
        }
        return $false
    } catch {
        return $false
    }
}

function Invoke-Installation {
    param(
        [string]$packagePath,
        [bool]$showSuccessMessage = $true,
        [bool]$allUsers = $true
    )
    try {
        $statusLabel.Text = T 'StatusInstalling'
        $progressBar.Value = 0

        # Show splash during the entire install process
        Show-Splash -Message (T 'InstallSplashMsg')
        [System.Windows.Forms.Application]::DoEvents()

        # Known framework dependency name patterns
        $frameworkPattern = 'Microsoft\.(NET\.Native|VCLibs|UI\.Xaml|WinJS|WindowsAppRuntime|WinAppRuntime)'

        $allFiles = Get-ChildItem -Path $packagePath -Include *.appx,*.appxbundle,*.msix,*.msixbundle,*.exe,*.msi -Recurse
        $bundles  = @($allFiles | Where-Object { $_.Name -match '\.(appxbundle|msixbundle)$' })
        $singles  = @($allFiles | Where-Object { $_.Name -match '\.(appx|msix)$' -and $_.Name -notmatch 'BlockMap' })
        $installers = @($allFiles | Where-Object { $_.Name -match '\.(exe|msi)$' })

        # Classify each single package as framework-dep or standalone app
        $frameworkFiles  = [System.Collections.ArrayList]@()
        $standaloneFiles = [System.Collections.ArrayList]@()
        foreach ($sf in $singles) {
            $baseName = ($sf.Name -split '_')[0]
            if ($baseName -match $frameworkPattern) {
                [void]$frameworkFiles.Add($sf)
            } else {
                [void]$standaloneFiles.Add($sf)
            }
        }

        # Build install queue: bundles first, then standalone single-apps
        # Framework files are NOT in the queue — they are only used as -DependencyPackagePath
        $installQueue = [System.Collections.ArrayList]@()
        foreach ($b in $bundles)        { [void]$installQueue.Add($b) }
        foreach ($s in $standaloneFiles) { [void]$installQueue.Add($s) }
        foreach ($i in $installers)     { [void]$installQueue.Add($i) }

        # Edge case: only frameworks present (user selected deps only) - install ALL individually
        if ($installQueue.Count -eq 0 -and $frameworkFiles.Count -gt 0) {
            foreach ($ff in ($frameworkFiles | Sort-Object Length -Descending)) {
                [void]$installQueue.Add($ff)
            }
            $frameworkFiles = @()  # each installs standalone, no remaining dep files
        }

        $totalPkgs    = $installQueue.Count
        $currentPkg   = 0
        $successCount = 0
        $failedCount  = 0
        $incompatibleList = [System.Collections.ArrayList]@()
        $sysProtected = 'Microsoft\.Copilot|Microsoft\.549981C3F5F10|Microsoft\.Windows\.Cortana'

        foreach ($pkgFile in $installQueue) {
            $currentPkg++
            $pct = [math]::Round(($currentPkg / [Math]::Max(1,$totalPkgs)) * 100)
            $progressBar.Value = $pct
            $statusLabel.Text  = (T 'StatusReadingManifest')
            [System.Windows.Forms.Application]::DoEvents()

            if ($pkgFile.Name -match $sysProtected) {
                $item = $listView.Items | Where-Object { $_.Text -eq $pkgFile.Name }
                if ($item) { Update-ListViewStatus -Item $item -Status "$(T 'TagSkip') $(T 'StatusSkipSystem')" -Type "Skip" }
                continue
            }

            # OS build compatibility check
            $manifestInfo = Get-PackageManifestInfo -PackageFile $pkgFile
            $currentBuild = [System.Environment]::OSVersion.Version.Build
            if ($manifestInfo.MinOSVersion -ne "Unknown") {
                try {
                    $requiredBuild = [int](($manifestInfo.MinOSVersion -split '\.')[2])
                    if ($requiredBuild -gt $currentBuild) {
                        $failedCount++
                        $reason = "Incompatible: requires build $requiredBuild (current: $currentBuild)"
                        $item = $listView.Items | Where-Object { $_.Text -eq $pkgFile.Name }
                        if ($item) { Update-ListViewStatus -Item $item -Status "$(T 'TagFail') $reason" -Type "Error" }
                        [void]$incompatibleList.Add("$($pkgFile.Name): $reason")
                        continue
                    }
                } catch {}
            }

            # Read manifest for required dependency names + MinVersion
            $requiredDepNames = @{}
            try {
                Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
                $zip = [System.IO.Compression.ZipFile]::OpenRead($pkgFile.FullName)
                $mEntry = $zip.Entries | Where-Object {
                    $_.FullName -eq 'AppxBundleManifest.xml' -or
                    $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml' -or
                    $_.FullName -eq 'AppxManifest.xml'
                } | Select-Object -First 1
                if ($mEntry) {
                    $rdr = New-Object System.IO.StreamReader($mEntry.Open())
                    $xmlDoc = [xml]$rdr.ReadToEnd(); $rdr.Close()
                    $depNodes = $xmlDoc.SelectNodes("//*[local-name()='PackageDependency']")
                    foreach ($dn in $depNodes) {
                        $dName = $dn.GetAttribute("Name")
                        $dMinV = $dn.GetAttribute("MinVersion")
                        if ($dName) {
                            $requiredDepNames[$dName] = if ($dMinV) { try { [Version]$dMinV } catch { [Version]"0.0.0.0" } } else { [Version]"0.0.0.0" }
                        }
                    }
                }
                $zip.Dispose()
            } catch { <# manifest read failed #> }

            # Match available files to manifest deps
            $matchedDepPaths = [System.Collections.ArrayList]@()
            $missingDeps     = [System.Collections.ArrayList]@()

            if ($requiredDepNames.Count -gt 0) {
                foreach ($depName in $requiredDepNames.Keys) {
                    $minVer = $requiredDepNames[$depName]
                    $candidates = @($singles | Where-Object {
                        $bn = ($_.Name -split '_')[0]
                        $bn -match [regex]::Escape($depName)
                    })
                    if ($candidates.Count -gt 0) {
                        $best = $null; $bestVer = [Version]"0.0.0.0"
                        foreach ($c in $candidates) {
                            $parts = $c.Name -split '_'
                            if ($parts.Count -ge 2) {
                                try {
                                    $v = [Version]$parts[1]
                                    if ($v -ge $minVer -and $v -gt $bestVer) { $best = $c; $bestVer = $v }
                                } catch { if (-not $best) { $best = $c } }
                            } else { if (-not $best) { $best = $c } }
                        }
                        if ($best) { [void]$matchedDepPaths.Add($best.FullName) }
                        else       { [void]$missingDeps.Add("$depName (>= $minVer)") }
                    } else {
                        # Check if already installed on the system
                        $installedPkg = Get-AppxPackage -Name "*$depName*" -ErrorAction SilentlyContinue
                        $alreadyInstalled = $false
                        foreach ($pkg in $installedPkg) {
                            try { if ([version]$pkg.Version -ge $minVer) { $alreadyInstalled = $true; break } } catch {}
                        }
                        if (-not $alreadyInstalled) { [void]$missingDeps.Add("$depName (>= $minVer)") }
                    }
                }

                # Warn user about missing deps
                if ($missingDeps.Count -gt 0) {
                    $depListStr = "`n`n" + (($missingDeps | ForEach-Object { "  - $_" }) -join "`n") + "`n`n"
                    $warnMsg = (T 'StatusInstallDepConfirm') -f $depListStr
                    $diagRes = Show-DependencyConfirm -Message $warnMsg
                    
                    if ($diagRes -eq [System.Windows.Forms.DialogResult]::Retry) {
                        $itemsToFetch = [System.Collections.Generic.List[string]]::new()
                        $itemsToFetch.Add((($pkgFile.Name -split '_')[0]))
                        foreach($md in $missingDeps) {
                            if ($md -match '^([^\s]+)') {
                                $res = Resolve-StoreProductId -StoreRef $matches[1]
                                $itemsToFetch.Add($(if ($res.Id -ne "N/A") { $res.Id } else { $matches[1] }))
                            }
                        }
                        $productIdTextBox.Text = ($itemsToFetch | Select-Object -Unique) -join ", "
                        $fetchButton.PerformClick()
                        return # Abort installation to let user download
                    }
                    if ($diagRes -ne [System.Windows.Forms.DialogResult]::Yes) {
                        $item = $listView.Items | Where-Object { $_.Text -eq $pkgFile.Name }
                        if ($item) { Update-ListViewStatus -Item $item -Status "$(T 'TagCancel') $(T 'StatusCancelDeps')" -Type "Skip" }
                        $failedCount++
                        $incompatibleList += "$($pkgFile.Name): Missing deps - user cancelled"
                        continue
                    }
                }

                foreach ($dp in $matchedDepPaths) {
                    $dpName = [System.IO.Path]::GetFileName($dp)
                    $item = $listView.Items | Where-Object { $_.Text -eq $dpName }
                    if ($item) { Update-ListViewStatus -Item $item -Status (T 'StatusInstallDepAuto') -Type "Info" }
                }
            }
            # If no manifest deps found, install with no dep args (don't blindly use all singles)
            [System.Windows.Forms.Application]::DoEvents()

            # Install: main package + only its true deps
            $statusLabel.Text = "Installing: $($pkgFile.Name) ($currentPkg/$totalPkgs)"
            [System.Windows.Forms.Application]::DoEvents()

            $installed = $false; $reason = ""
            $ext = $pkgFile.Extension.ToLower()

            if ($ext -eq ".exe" -or $ext -eq ".msi") {
                try {
                    $pInfo = New-Object System.Diagnostics.ProcessStartInfo
                    if ($ext -eq ".msi") {
                        $pInfo.FileName = "msiexec.exe"
                        $pInfo.Arguments = "/i `"$($pkgFile.FullName)`" /qn /norestart"
                    } else {
                        $pInfo.FileName = $pkgFile.FullName
                        $pInfo.Arguments = "/silent /install"
                    }
                    $pInfo.Verb = "runas"
                    $pInfo.WindowStyle = "Hidden"
                    $proc = [System.Diagnostics.Process]::Start($pInfo)
                    $proc.WaitForExit()
                    if ($proc.ExitCode -eq 0 -or $proc.ExitCode -eq 3010) {
                        $installed = $true
                        $reason = "Installer Success ($($proc.ExitCode))"
                    } else { $reason = "Installer failed with code $($proc.ExitCode)" }
                } catch { $reason = "Launch failed: $($_.Exception.Message)" }
            } else {
                # ── MSIX/APPX/BUNDLE INSTALL PIPELINE ──────────────────────
                # Reference-inspired strategy chain. Each step is tried only if the previous failed.
                # Strategies are ordered from "cleanest / safest" to "most invasive":
                #
                #   1. Windows.Management.Deployment.PackageManager COM API
                #      (DeferRegistrationWhenPackagesAreInUse + ForceUpdateFromAnyVersion)
                #      — fast, supports real progress events, survives "in-use" locks.
                #
                #   2. Self-signed cert + COM API (only for unsigned packages)
                #      — mirrors AppControlManager's approach to sideloading unsigned MSIX.
                #
                #   3. Add-AppxProvisionedPackage -Online (classic all-users path).
                #
                #   4. TrustedInstaller elevation (forced for restricted-capability packages,
                #      or when step 3 returns 0x80070005 / access denied).
                #
                #   5. Add-AppxPackage current-user fallback (last resort).
                # ────────────────────────────────────────────────────────────

                $pkgNeedsElevation = Test-PackageNeedsElevation -FilePath $pkgFile.FullName

                # ── Strategy 1: COM API (primary path for all-users installs) ──
                if ($allUsers -and -not $pkgNeedsElevation) {
                    $statusLabel.Text = T 'StatusDeployComRunning'
                    [System.Windows.Forms.Application]::DoEvents()
                    $comResult = Invoke-ComDeployInstall -PackagePath $pkgFile.FullName `
                                                         -DependencyPaths $matchedDepPaths `
                                                         -AllUsers $allUsers `
                                                         -ListItem $item
                    if ($comResult.Success) {
                        $installed = $true; $reason = $comResult.Reason
                    } else {
                        $reason = $comResult.Reason
                        # ── Strategy 2: If package is unsigned, self-sign and retry via COM ──
                        $isSigned = Test-PackageIsSigned -FilePath $pkgFile.FullName
                        $looksLikeSignatureIssue = ($reason -match '0x800B0100|0x800B0109|0x800B010A|untrusted|not signed|no signature')
                        if ((-not $isSigned) -or $looksLikeSignatureIssue) {
                            if ($statusLabel) { $statusLabel.Text = T 'StatusSigningPackage'; [System.Windows.Forms.Application]::DoEvents() }
                            $signedResult = Install-PackageWithSelfSignedCert -PackagePath $pkgFile.FullName `
                                                                              -DependencyPaths $matchedDepPaths `
                                                                              -ListItem $item
                            if ($signedResult.Success) {
                                $installed = $true; $reason = $signedResult.Reason
                            } else {
                                # keep the signing reason as the current failure reason so logs stay informative
                                $reason = "$reason | Signing: $($signedResult.Reason)"
                            }
                        }
                    }
                }

                # ── Strategy 3: Add-AppxProvisionedPackage (classic all-users) ──
                if (-not $installed -and $allUsers) {
                    if ($pkgNeedsElevation) {
                        # Restricted capability package — go straight to TrustedInstaller
                        if ($statusLabel) { $statusLabel.Text = T 'StatusFallbackTI'; [System.Windows.Forms.Application]::DoEvents() }
                        $depArgs = if ($matchedDepPaths.Count -gt 0) {
                            " -DependencyPackagePath @('" + ($matchedDepPaths -join "','") + "')"
                        } else { "" }
                        $tiCmd = "Add-AppxProvisionedPackage -Online -PackagePath '$($pkgFile.FullName)' -SkipLicense$depArgs"
                        $tiOk = Invoke-AsTrustedInstaller -Command $tiCmd
                        if ($tiOk) { $installed = $true; $reason = T 'StatusOkTI' }
                        else {
                            # TI failed — try Add-AppxPackage AllUsers fallback
                            try {
                                $params2 = @{ Path=$pkgFile.FullName; ErrorAction='Stop'; ForceApplicationShutdown=$true; ForceUpdateFromAnyVersion=$true }
                                if ($matchedDepPaths.Count -gt 0) { $params2['DependencyPath'] = [string[]]$matchedDepPaths }
                                $cmdInfoE = Get-Command Add-AppxPackage -ErrorAction SilentlyContinue
                                if ($cmdInfoE -and $cmdInfoE.Parameters.ContainsKey('AllUsers')) { $params2['AllUsers']=$true }
                                Add-AppxPackage @params2
                                $installed = $true; $reason = T 'StatusOkAllUsers'
                            } catch { $reason = $_.Exception.Message }
                        }
                    } else {
                        if ($statusLabel) { $statusLabel.Text = T 'StatusFallbackProvision'; [System.Windows.Forms.Application]::DoEvents() }
                        try {
                            $params = @{ Online=$true; PackagePath=$pkgFile.FullName; SkipLicense=$true; ErrorAction='Stop' }
                            if ($matchedDepPaths.Count -gt 0) { $params['DependencyPackagePath'] = [string[]]$matchedDepPaths }
                            Add-AppxProvisionedPackage @params | Out-Null
                            $installed = $true; $reason = T 'StatusOkAllUsers'
                        }
                        catch {
                            $hr = '{0:X8}' -f $_.Exception.HResult
                            if ($hr -match '80070005') {
                                if ($statusLabel) { $statusLabel.Text = T 'StatusFallbackTI'; [System.Windows.Forms.Application]::DoEvents() }
                                $depArgs = if ($matchedDepPaths.Count -gt 0) {
                                    " -DependencyPackagePath @('" + ($matchedDepPaths -join "','") + "')"
                                } else { "" }
                                $tiCmd = "Add-AppxProvisionedPackage -Online -PackagePath '$($pkgFile.FullName)' -SkipLicense$depArgs"
                                $tiOk = Invoke-AsTrustedInstaller -Command $tiCmd
                                if ($tiOk) { $installed = $true; $reason = T 'StatusOkTI' }
                            }
                            if (-not $installed) { $reason = $_.Exception.Message }
                        }
                    }
                }

                # ── Strategy 4: Add-AppxPackage (current-user fallback) ──
                if (-not $installed) {
                    if ($statusLabel) { $statusLabel.Text = T 'StatusFallbackUser'; [System.Windows.Forms.Application]::DoEvents() }
                    try {
                        $params = @{ Path=$pkgFile.FullName; ErrorAction='Stop'; ForceApplicationShutdown=$true; ForceUpdateFromAnyVersion=$true }
                        if ($matchedDepPaths.Count -gt 0) { $params['DependencyPath'] = [string[]]$matchedDepPaths }
                        Add-AppxPackage @params
                        $installed = $true; $reason = T 'StatusOkUser'
                    }
                    catch { $reason = $_.Exception.Message }
                }
            }

            # Update UI
            $item = $listView.Items | Where-Object { $_.Text -eq $pkgFile.Name }
            if ($installed) {
                $successCount++
                if ($item) { Update-ListViewStatus -Item $item -Status "$(T 'TagOk') $reason" -Type "Success" }
                foreach ($dp in $matchedDepPaths) {
                    $dpName = [System.IO.Path]::GetFileName($dp)
                    $dItem = $listView.Items | Where-Object { $_.Text -eq $dpName }
                    if ($dItem) { Update-ListViewStatus -Item $dItem -Status "$(T 'TagOk') $(T 'StatusOkDep')" -Type "Success" }
                }
            } else {
                $failedCount++
                $resolvedReason = Resolve-AppxError -ErrorMessage $reason -PackagePath $pkgFile.FullName
                if ($item) { Update-ListViewStatus -Item $item -Status $resolvedReason -Type "Error" }
                [void]$incompatibleList.Add("$($pkgFile.Name): $resolvedReason")
            }
        }

        $statusLabel.Text  = (T 'StatusInstallDone') -f $successCount, $failedCount
        $progressBar.Value = 100

        # Hide splash before showing the result dialog so the user sees the outcome clearly
        Hide-Splash

        if ($incompatibleList.Count -gt 0) {
            $msg = (T 'InstallResultIssues') -f ($incompatibleList -join "`n")
            Show-InfoDialog -Message $msg -Title (T 'InstallResultTitle') -Type 'Warning' -OkText (T 'MsgOk')
        } elseif ($showSuccessMessage) {
            Show-InfoDialog -Message (T 'InstallResultSuccess') -Title (T 'InstallResultTitle') -Type 'Success' -OkText (T 'MsgOk')
        }
    }
    catch {
        Show-Toast -Message $_.Exception.Message -Type "Error"
    }
    finally {
        # Guarantee splash is gone even on exceptions
        Hide-Splash
    }
}

# ─── Store Product ID + Category ID lookup ─────────────────────────
# Product IDs: 9-16 char codes e.g. "9NKSQGP7F2NH" or "XP89DCGQ3K6VLD"
# Resolution order:
#   1. SourceUrl contains apps.microsoft.com/detail/{ID} → extract directly
#   2. StoreRef itself is a Store URL → extract ID
#   3. StoreRef is already a Product ID (9-16 alphanum, no underscore)
#   4. PackageList: match Identity (package name) → get Family URL
#   5. displaycatalog API with PFN (also returns CategoryId)
#   6. displaycatalog API with package name
$script:storeIdCache = @{}

function Get-ProductIdFromUrl {
    param([string]$Url)
    if ([string]::IsNullOrWhiteSpace($Url)) { return $null }
    if ($Url -match '(?i)apps\.microsoft\.com/(?:[a-z]{2}-[a-z]{2}/)?(?:store/)?detail/(?:[^/]+/)?([A-Za-z0-9]{9,16})(?:[/?#]|$)') {
        return $matches[1].ToUpper()
    }
    return $null
}

function Resolve-StoreProductId {
    param(
        [string]$StoreRef  = "",
        [string]$SourceUrl = ""
    )
    $cacheKey = if (-not [string]::IsNullOrWhiteSpace($SourceUrl)) { $SourceUrl } else { $StoreRef }
    if ([string]::IsNullOrWhiteSpace($cacheKey)) {
        return @{ Id = "N/A"; CategoryId = ""; Source = "empty" }
    }
    if ($script:storeIdCache.ContainsKey($cacheKey)) {
        $c = $script:storeIdCache[$cacheKey]
        return @{ Id = $c.Id; CategoryId = $c.CatId; Source = "cached" }
    }

    # 1. SourceUrl (original fetch URL — most reliable)
    $idFromSource = Get-ProductIdFromUrl -Url $SourceUrl
    if ($idFromSource) {
        $script:storeIdCache[$cacheKey] = @{ Id = $idFromSource; CatId = "" }
        return @{ Id = $idFromSource; CategoryId = ""; Source = "sourceurl" }
    }

    # 2. StoreRef itself is a Store URL
    $idFromRef = Get-ProductIdFromUrl -Url $StoreRef
    if ($idFromRef) {
        $script:storeIdCache[$cacheKey] = @{ Id = $idFromRef; CatId = "" }
        return @{ Id = $idFromRef; CategoryId = ""; Source = "storerefurl" }
    }

    # 3. StoreRef is already a Product ID
    if ($StoreRef -match '^[A-Za-z0-9]{9,16}$' -and $StoreRef -notmatch '_' -and $StoreRef -notmatch '\.') {
        $up = $StoreRef.ToUpper()
        $script:storeIdCache[$cacheKey] = @{ Id = $up; CatId = "" }
        return @{ Id = $up; CategoryId = ""; Source = "direct" }
    }

    # 4. PackageList: match by Identity (package name without hash) or PFN
    $cleanRef = ($StoreRef -split '_')[0]
    foreach ($p in $PackageList) {
        $iMatch = (-not [string]::IsNullOrWhiteSpace($p.Identity)) -and (
            $p.Identity.Trim() -eq $cleanRef -or $p.Identity.Trim() -eq $StoreRef
        )
        $fMatch = (-not [string]::IsNullOrWhiteSpace($p.Family)) -and (
            $p.Family.Trim() -eq $StoreRef -or $p.Family.Trim() -match [regex]::Escape($cleanRef)
        )
        if ($iMatch -or $fMatch) {
            $pid2 = Get-ProductIdFromUrl -Url $p.Family.Trim()
            if ($pid2) {
                $script:storeIdCache[$cacheKey] = @{ Id = $pid2; CatId = "" }
                return @{ Id = $pid2; CategoryId = ""; Source = "packagelist" }
            }
        }
    }

    # 5. displaycatalog API with PFN (StoreRef contains '_')
    if ($StoreRef -match '_') {
        try {
            $enc = [System.Uri]::EscapeDataString($StoreRef)
            $apiUrl = "https://displaycatalog.mp.microsoft.com/v7.0/products/lookup?alternateId=PackageFamilyName&value=$enc&market=US&languages=en-US"
            $resp = Invoke-RestMethod -Uri $apiUrl -TimeoutSec 8 -ErrorAction Stop
            if ($resp -and $resp.Products -and $resp.Products.Count -gt 0) {
                $prod = $resp.Products[0]
                $pid3 = $prod.ProductId
                $cid  = if ($prod.LocalizedProperties -and $prod.LocalizedProperties.Count -gt 0) {
                            $prod.LocalizedProperties[0].CategoryId
                        } elseif ($prod.CategoryId) { $prod.CategoryId } else { "" }
                if ($pid3 -match '^[A-Za-z0-9]{9,16}$') {
                    $script:storeIdCache[$cacheKey] = @{ Id = $pid3.ToUpper(); CatId = $cid }
                    return @{ Id = $pid3.ToUpper(); CategoryId = $cid; Source = "displaycatalog-pfn" }
                }
            }
        } catch {}
    }

    # 6. displaycatalog API with package name (cleanRef, no hash)
    if (-not [string]::IsNullOrWhiteSpace($cleanRef) -and $cleanRef -ne $StoreRef) {
        try {
            $enc2 = [System.Uri]::EscapeDataString($cleanRef)
            $apiUrl2 = "https://displaycatalog.mp.microsoft.com/v7.0/products/lookup?alternateId=PackageName&value=$enc2&market=US&languages=en-US"
            $resp2 = Invoke-RestMethod -Uri $apiUrl2 -TimeoutSec 8 -ErrorAction Stop
            if ($resp2 -and $resp2.Products -and $resp2.Products.Count -gt 0) {
                $prod2 = $resp2.Products[0]
                $pid4  = $prod2.ProductId
                $cid2  = if ($prod2.LocalizedProperties -and $prod2.LocalizedProperties.Count -gt 0) {
                             $prod2.LocalizedProperties[0].CategoryId
                         } elseif ($prod2.CategoryId) { $prod2.CategoryId } else { "" }
                if ($pid4 -match '^[A-Za-z0-9]{9,16}$') {
                    $script:storeIdCache[$cacheKey] = @{ Id = $pid4.ToUpper(); CatId = $cid2 }
                    return @{ Id = $pid4.ToUpper(); CategoryId = $cid2; Source = "displaycatalog-name" }
                }
            }
        } catch {}
    }

    $script:storeIdCache[$cacheKey] = @{ Id = "N/A"; CatId = "" }
    return @{ Id = "N/A"; CategoryId = ""; Source = "notfound" }
}

function Reset-Form {
    $packageCombo.SelectedIndex = -1
    $productIdTextBox.Clear()
    $listView.Items.Clear()
    $progressBar.Value = 0
    $statusLabel.Text = T 'StatusReady'
    $downloadButton.Enabled = $false
    $installAppsButton.Enabled = $false
    $script:lastPackagePath = $null
    if ($script:droppedPackageFolder -and (Test-Path $script:droppedPackageFolder)) {
        Remove-Item $script:droppedPackageFolder -Recurse -Force -ErrorAction SilentlyContinue
    }
    $script:droppedPackageFolder = $null
    # Restore default Arch/Ring selections — update both the visible ComboBoxes
    # and the hidden RadioButton stubs (kept in sync for downstream code paths).
    if ($archCombo) { $archCombo.SelectedItem = $detectedArchName }
    if ($ringCombo) { $ringCombo.SelectedIndex = 0 }
    $archX64.Checked    = ($detectedArchName -eq 'x64')
    $archX86.Checked    = ($detectedArchName -eq 'x86')
    $archArm64.Checked  = ($detectedArchName -eq 'ARM64')
    $archArm.Checked    = ($detectedArchName -eq 'ARM')
    $ringRetail.Checked = $true
    $ringRP.Checked = $false; $ringWIF.Checked = $false; $ringWIS.Checked = $false
}

# Create main form
$form = New-Object System.Windows.Forms.Form
$script:mainForm = $form
$form.Text = "Microsoft Store App Manager 1.7.0"
$form.Size = New-Object System.Drawing.Size(800, 560)
$form.StartPosition = "CenterScreen"
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$form.MinimumSize = New-Object System.Drawing.Size(750, 460)

# ── Drag & Drop (form-wide) ──
# AllowDrop is set on BOTH the form and the listView (below). The handlers are
# bound further down in the script via $dragEnterHandler / $dragDropHandler.
#
# NOTE on elevated (Admin) mode: Windows' UIPI can silently block drops from
# Explorer (which runs at Medium IL) onto elevated apps (High IL). If you find
# that drag-and-drop doesn't work when running as Administrator, use the new
# "Browse Packages" button next to Reset instead — it does the same thing.
# We intentionally do NOT call ChangeWindowMessageFilterEx via Add-Type because
# building inline C# on every launch is unreliable inside this runspace and
# can break other Add-Type blocks used by the download engine.
$form.AllowDrop = $true

# ═══════════════════════════════════════════════════════════════════════
# COMPACT LAYOUT — No GroupBoxes, flat single-row toolbar style
# ═══════════════════════════════════════════════════════════════════════

# Package combobox (row 1) - full width minus lang/info buttons
$packageCombo = New-Object System.Windows.Forms.ComboBox
$packageCombo.Location = New-Object System.Drawing.Point(10, 10)
$packageCombo.Size = New-Object System.Drawing.Size(580, 25)
$packageCombo.DropDownStyle = "DropDown"
$packageCombo.AutoCompleteMode = "SuggestAppend"
$packageCombo.AutoCompleteSource = "ListItems"
$packageCombo.Cursor = [System.Windows.Forms.Cursors]::Hand
$packageCombo.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$packageCombo.BackColor = [System.Drawing.SystemColors]::Window
$packageCombo.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($packageCombo)

# URL / Product ID TextBox (row 2) — with native Win32 cue banner placeholder
$productIdTextBox = New-Object System.Windows.Forms.TextBox
$productIdTextBox.Location = New-Object System.Drawing.Point(10, 42)
$productIdTextBox.Size = New-Object System.Drawing.Size(580, 25)
$productIdTextBox.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($productIdTextBox)

# Input type selector dropdown — sits to the right of the textbox on row 2
$inputTypeCombo = New-Object System.Windows.Forms.ComboBox
$inputTypeCombo.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$inputTypeCombo.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$inputTypeCombo.Cursor = [System.Windows.Forms.Cursors]::Hand
$inputTypeCombo.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$inputTypeCombo.Items.AddRange(@("Auto","URL","PackageFamilyName","CategoryID"))
$inputTypeCombo.SelectedIndex = 0
$form.Controls.Add($inputTypeCombo)

# Hidden label kept for Apply-Lang backward compatibility (we update cue banner via SendMessage)
$productIdLabel = New-Object System.Windows.Forms.Label
$productIdLabel.Visible = $false
$productIdLabel.Text = "Paste Microsoft Store URL or Product ID"
$form.Controls.Add($productIdLabel)

# Native Win32 cue banner — shows hint INSIDE the textbox when empty, never affects .Text
if (-not ('Win32Cue' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class Win32Cue {
    [DllImport("user32.dll", CharSet=CharSet.Auto)]
    public static extern IntPtr SendMessage(IntPtr hWnd, int Msg, IntPtr wParam, string lParam);
}
'@ -ErrorAction SilentlyContinue
}
$script:SetCueBanner = {
    param($tb, [string]$hint)
    try {
        if ($tb -and $tb.IsHandleCreated) {
            $EM_SETCUEBANNER = 0x1501
            [void][Win32Cue]::SendMessage($tb.Handle, $EM_SETCUEBANNER, [IntPtr]1, $hint)
        }
    } catch {}
}
# Apply on handle creation (safe timing)
$productIdTextBox.Add_HandleCreated({
    & $script:SetCueBanner $productIdTextBox $productIdLabel.Text
})

# Row 3: Fetch | Check Installed | Arch dropdown | Ring dropdown  (single flat row)
$fetchButton = New-Object System.Windows.Forms.Button
$fetchButton.Location = New-Object System.Drawing.Point(10, 76)
$fetchButton.Size = New-Object System.Drawing.Size(170, 26)
$fetchButton.Text = "Fetch Package Information"
$fetchButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$fetchButton.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($fetchButton)

# Check Installed Apps (kept per user request - EXCEPTION)
$installedAppsButton = New-Object System.Windows.Forms.Button
$installedAppsButton.Location = New-Object System.Drawing.Point(186, 76)
$installedAppsButton.Size = New-Object System.Drawing.Size(150, 26)
$installedAppsButton.Text = "Check Installed Apps"
$installedAppsButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$installedAppsButton.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($installedAppsButton)

# Compatibility stub — packageGroup placeholder (some code paths may reference it)
$packageGroup = New-Object System.Windows.Forms.Label
$packageGroup.Visible = $false
$packageGroup.Text = "Choose Package"
$form.Controls.Add($packageGroup)

# Language toggle button - top-right corner
$langButton = New-Object System.Windows.Forms.Button
$langButton.Text = "TR"
$langButton.Size = New-Object System.Drawing.Size(42, 22)
$langButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$langButton.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
$langButton.FlatAppearance.BorderSize = 1
$langButton.BackColor = [System.Drawing.SystemColors]::Control
$langButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$langButton.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($langButton)
$langButton.Add_Click({
    if ($script:Lang -eq 'EN') { $script:Lang = 'TR' } else { $script:Lang = 'EN' }
    Apply-Lang
})

# About / Info button - top-right corner next to lang button
$infoButton = New-Object System.Windows.Forms.Button
$infoButton.Text = "i"
$infoButton.Size = New-Object System.Drawing.Size(24, 22)
$infoButton.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$infoButton.Font = New-Object System.Drawing.Font("Segoe UI", 9, ([System.Drawing.FontStyle]::Italic -bor [System.Drawing.FontStyle]::Bold))
$infoButton.FlatAppearance.BorderSize = 1
$infoButton.BackColor = [System.Drawing.SystemColors]::Control
$infoButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$infoButton.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($infoButton)
$infoButton.Add_Click({
    $aboutForm = New-Object System.Windows.Forms.Form
    $aboutForm.Text = ""
    $aboutForm.Size = New-Object System.Drawing.Size(320, 220)
    $aboutForm.StartPosition = "CenterParent"
    $aboutForm.FormBorderStyle = "None"
    $aboutForm.TopMost = $true
    $aboutForm.BackColor = $form.BackColor
    $aboutForm.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # Thin border matching system colors
    $aboutForm.Add_Paint({
        param($s, $e)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(130,130,130), 1)
        $e.Graphics.DrawRectangle($pen, 0, 0, $aboutForm.Width - 1, $aboutForm.Height - 1)
        $pen.Dispose()
    })

    # Close on click anywhere or losing focus
    $aboutForm.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Add_Deactivate({ $aboutForm.Close() })

    # Title bar using same system color as buttons/panels
    $titleBar = New-Object System.Windows.Forms.Panel
    $titleBar.Location = New-Object System.Drawing.Point(1, 1)
    $titleBar.Size = New-Object System.Drawing.Size(318, 28)
    $titleBar.BackColor = [System.Drawing.SystemColors]::Control
    $titleBar.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($titleBar)

    $lblTitleBar = New-Object System.Windows.Forms.Label
    $lblTitleBar.Text = T 'AboutTitle'
    $lblTitleBar.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblTitleBar.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblTitleBar.AutoSize = $true
    $lblTitleBar.BackColor = [System.Drawing.Color]::Transparent
    $lblTitleBar.Location = New-Object System.Drawing.Point(10, 7)
    $lblTitleBar.Add_MouseDown({ $aboutForm.Close() })
    $titleBar.Controls.Add($lblTitleBar)

    $lblX = New-Object System.Windows.Forms.Label
    $lblX.Text = "✕"
    $lblX.ForeColor = [System.Drawing.SystemColors]::GrayText
    $lblX.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblX.AutoSize = $true
    $lblX.BackColor = [System.Drawing.Color]::Transparent
    $lblX.Cursor = [System.Windows.Forms.Cursors]::Hand
    $lblX.Location = New-Object System.Drawing.Point(296, 7)
    $lblX.Add_MouseDown({ $aboutForm.Close() })
    $titleBar.Controls.Add($lblX)

    # Thin line under title bar
    $titleSep = New-Object System.Windows.Forms.Panel
    $titleSep.Size = New-Object System.Drawing.Size(318, 1)
    $titleSep.Location = New-Object System.Drawing.Point(1, 29)
    $titleSep.BackColor = [System.Drawing.Color]::FromArgb(200, 200, 200)
    $titleSep.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($titleSep)

    $px = 18
    $y  = 44

    $lblAppName = New-Object System.Windows.Forms.Label
    $lblAppName.Text = "Microsoft Store App Manager"
    $lblAppName.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $lblAppName.AutoSize = $true
    $lblAppName.BackColor = [System.Drawing.Color]::Transparent
    $lblAppName.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblAppName.Location = New-Object System.Drawing.Point($px, $y)
    $lblAppName.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($lblAppName)
    $y += 26

    $lblVer = New-Object System.Windows.Forms.Label
    $lblVer.Text = T 'AboutVersion'
    $lblVer.ForeColor = [System.Drawing.SystemColors]::GrayText
    $lblVer.AutoSize = $true
    $lblVer.BackColor = [System.Drawing.Color]::Transparent
    $lblVer.Location = New-Object System.Drawing.Point($px, $y)
    $lblVer.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($lblVer)
    $y += 26

    $sep = New-Object System.Windows.Forms.Panel
    $sep.Size = New-Object System.Drawing.Size(282, 1)
    $sep.Location = New-Object System.Drawing.Point($px, $y)
    $sep.BackColor = [System.Drawing.Color]::FromArgb(210, 210, 210)
    $sep.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($sep)
    $y += 14

    $lblDevLabel = New-Object System.Windows.Forms.Label
    $lblDevLabel.Text = T 'AboutDeveloperLabel'
    $lblDevLabel.ForeColor = [System.Drawing.SystemColors]::GrayText
    $lblDevLabel.AutoSize = $true
    $lblDevLabel.BackColor = [System.Drawing.Color]::Transparent
    $lblDevLabel.Location = New-Object System.Drawing.Point($px, $y)
    $lblDevLabel.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($lblDevLabel)
    $y += 22

    $lblDevName = New-Object System.Windows.Forms.Label
    $lblDevName.Text = "Bensuslu11"
    $lblDevName.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $lblDevName.AutoSize = $true
    $lblDevName.BackColor = [System.Drawing.Color]::Transparent
    $lblDevName.ForeColor = [System.Drawing.SystemColors]::ControlText
    $lblDevName.Location = New-Object System.Drawing.Point($px, $y)
    $lblDevName.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($lblDevName)
    $y += 28

    $lblWebLabel = New-Object System.Windows.Forms.Label
    $lblWebLabel.Text = T 'AboutWebsiteLabel'
    $lblWebLabel.ForeColor = [System.Drawing.SystemColors]::GrayText
    $lblWebLabel.AutoSize = $true
    $lblWebLabel.BackColor = [System.Drawing.Color]::Transparent
    $lblWebLabel.Location = New-Object System.Drawing.Point($px, $y)
    $lblWebLabel.Add_MouseDown({ $aboutForm.Close() })
    $aboutForm.Controls.Add($lblWebLabel)
    $y += 22

    $lnkWeb = New-Object System.Windows.Forms.LinkLabel
    $lnkWeb.Text = "www.tnctr.com"
    $lnkWeb.AutoSize = $true
    $lnkWeb.BackColor = [System.Drawing.Color]::Transparent
    $lnkWeb.Location = New-Object System.Drawing.Point($px, $y)
    $lnkWeb.Add_LinkClicked({ Start-Process "https://www.tnctr.com" })
    $aboutForm.Controls.Add($lnkWeb)

    $aboutForm.ShowDialog() | Out-Null
})

# Detect system architecture FIRST (used by labels)
$sysArch = [System.Runtime.InteropServices.RuntimeInformation]::OSArchitecture
$isARM64  = $sysArch -eq [System.Runtime.InteropServices.Architecture]::Arm64
$isX86    = [System.Environment]::Is64BitOperatingSystem -eq $false
$isX64    = -not $isARM64 -and -not $isX86
$detectedArchName = if ($isARM64) { "ARM64" } elseif ($isX86) { "x86" } else { "x64" }

# ─── Compact Arch label + ComboBox ───────────────────────────────────
$archLabel = New-Object System.Windows.Forms.Label
$archLabel.Location = New-Object System.Drawing.Point(346, 80)
$archLabel.Size = New-Object System.Drawing.Size(38, 20)
$archLabel.Text = "Arch:"
$archLabel.TextAlign = 'MiddleLeft'
$archLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($archLabel)

$archCombo = New-Object System.Windows.Forms.ComboBox
$archCombo.Location = New-Object System.Drawing.Point(384, 77)
$archCombo.Size = New-Object System.Drawing.Size(90, 25)
$archCombo.DropDownStyle = "DropDownList"
$archCombo.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$archCombo.Cursor = [System.Windows.Forms.Cursors]::Hand
$archCombo.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
[void]$archCombo.Items.AddRange(@('x64','x86','ARM64','ARM'))
$archCombo.SelectedItem = $detectedArchName
$form.Controls.Add($archCombo)

# ─── Compact Ring label + ComboBox ───────────────────────────────────
$ringLabel = New-Object System.Windows.Forms.Label
$ringLabel.Location = New-Object System.Drawing.Point(482, 80)
$ringLabel.Size = New-Object System.Drawing.Size(38, 20)
$ringLabel.Text = "Ring:"
$ringLabel.TextAlign = 'MiddleLeft'
$ringLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($ringLabel)

$ringCombo = New-Object System.Windows.Forms.ComboBox
$ringCombo.Location = New-Object System.Drawing.Point(520, 77)
$ringCombo.Size = New-Object System.Drawing.Size(90, 25)
$ringCombo.DropDownStyle = "DropDownList"
$ringCombo.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$ringCombo.Cursor = [System.Windows.Forms.Cursors]::Hand
$ringCombo.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left
[void]$ringCombo.Items.AddRange(@('Retail','Preview','Fast','Slow'))
$ringCombo.SelectedIndex = 0
$form.Controls.Add($ringCombo)

# ─── Hidden RadioButton stubs for backward compatibility ─────────────
# (Old code references .Checked on these; we keep them synced with ComboBox)
$archGroup = New-Object System.Windows.Forms.Panel
$archGroup.Visible = $false
$archGroup.Text = "Architecture"
$form.Controls.Add($archGroup)

$archX64 = New-Object System.Windows.Forms.RadioButton
$archX64.Text = "x64"; $archX64.Visible = $false
$archGroup.Controls.Add($archX64)
$archX86 = New-Object System.Windows.Forms.RadioButton
$archX86.Text = "x86"; $archX86.Visible = $false
$archGroup.Controls.Add($archX86)
$archArm64 = New-Object System.Windows.Forms.RadioButton
$archArm64.Text = "ARM64"; $archArm64.Visible = $false
$archGroup.Controls.Add($archArm64)
$archArm = New-Object System.Windows.Forms.RadioButton
$archArm.Text = "ARM"; $archArm.Visible = $false
$archGroup.Controls.Add($archArm)

$ringGroup = New-Object System.Windows.Forms.Panel
$ringGroup.Visible = $false
$ringGroup.Text = "Ring"
$form.Controls.Add($ringGroup)

$ringRetail = New-Object System.Windows.Forms.RadioButton
$ringRetail.Text = "Retail"; $ringRetail.Checked = $true; $ringRetail.Visible = $false
$ringGroup.Controls.Add($ringRetail)
$ringRP = New-Object System.Windows.Forms.RadioButton
$ringRP.Text = "Preview"; $ringRP.Visible = $false
$ringGroup.Controls.Add($ringRP)
$ringWIF = New-Object System.Windows.Forms.RadioButton
$ringWIF.Text = "Fast"; $ringWIF.Visible = $false
$ringGroup.Controls.Add($ringWIF)
$ringWIS = New-Object System.Windows.Forms.RadioButton
$ringWIS.Text = "Slow"; $ringWIS.Visible = $false
$ringGroup.Controls.Add($ringWIS)

# Sync Arch ComboBox -> hidden RadioButtons (keeps all downstream logic working)
$archCombo.Add_SelectedIndexChanged({
    $sel = [string]$archCombo.SelectedItem
    $archX64.Checked   = ($sel -eq 'x64')
    $archX86.Checked   = ($sel -eq 'x86')
    $archArm64.Checked = ($sel -eq 'ARM64')
    $archArm.Checked   = ($sel -eq 'ARM')
})
# Initialize RadioButton state from default system arch
$archX64.Checked   = ($detectedArchName -eq 'x64')
$archX86.Checked   = ($detectedArchName -eq 'x86')
$archArm64.Checked = ($detectedArchName -eq 'ARM64')
$archArm.Checked   = ($detectedArchName -eq 'ARM')

# Sync Ring ComboBox -> hidden RadioButtons
$ringCombo.Add_SelectedIndexChanged({
    $sel = [string]$ringCombo.SelectedItem
    $ringRetail.Checked = ($sel -eq 'Retail')
    $ringRP.Checked     = ($sel -eq 'Preview')
    $ringWIF.Checked    = ($sel -eq 'Fast')
    $ringWIS.Checked    = ($sel -eq 'Slow')
})

# ListView for packages - compact layout, positioned right after toolbar row
$listView = New-Object System.Windows.Forms.ListView
$listView.Location = New-Object System.Drawing.Point(10, 112)
$listView.Size = New-Object System.Drawing.Size(690, 290)
$listView.View = [System.Windows.Forms.View]::Details
$listView.FullRowSelect = $false
$listView.GridLines = $true
$listView.CheckBoxes = $true
$listView.MultiSelect = $true
$listView.Cursor = [System.Windows.Forms.Cursors]::Hand
$listView.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right -bor [System.Windows.Forms.AnchorStyles]::Bottom
$listView.Columns.Add("Package", 290)
$listView.Columns.Add("Version", 110)
$listView.Columns.Add("Size", 80)
$listView.Columns.Add("Status", -2)
$listView.AllowDrop = $true

# --- ImageList for Icons ---
$script:imageList = New-Object System.Windows.Forms.ImageList
$script:imageList.ImageSize = New-Object System.Drawing.Size(16, 16)
$script:imageList.ColorDepth = [System.Windows.Forms.ColorDepth]::Depth32Bit
# 0: Default/Ready, 1: Success (Green), 2: Error (Red), 3: Skip (Gray)
$script:imageList.Images.Add([System.Drawing.SystemIcons]::Information) | Out-Null
$script:imageList.Images.Add([System.Drawing.SystemIcons]::Question) | Out-Null # Placeholder for check
$script:imageList.Images.Add([System.Drawing.SystemIcons]::Error) | Out-Null
$script:imageList.Images.Add([System.Drawing.SystemIcons]::Warning) | Out-Null
$listView.SmallImageList = $script:imageList

# ── Drag & Drop / Browse: accept .appx/.msix/.exe/.msi files or folders ──
# The heavy lifting is in Add-PackagesFromPaths so BOTH the drop handler and
# the "Browse Packages" button (next to Reset) can reuse the exact same logic.
function Add-PackagesFromPaths {
    param(
        [Parameter(Mandatory=$true)]
        [string[]]$Paths,
        [string]$SourceLabel = 'drop'  # 'drop' or 'browse' — used for the status text
    )
    if (-not $Paths -or $Paths.Count -eq 0) { return 0 }

    $statusLabel.Text = T 'StatusDropScanning'
    $progressBar.Value = 0
    [System.Windows.Forms.Application]::DoEvents()

    # Create temp staging folder (shared across drop + browse — reuse existing one if present
    # so multiple drops/selections accumulate in the same session instead of scattering)
    if ($script:droppedPackageFolder -and (Test-Path $script:droppedPackageFolder)) {
        $stagingDir = $script:droppedPackageFolder
    } else {
        $stagingDir = Join-Path $env:TEMP "MSAM_DragDrop_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
        if (-not (Test-Path $stagingDir)) { New-Item -ItemType Directory -Path $stagingDir | Out-Null }
    }

    # Accept MSIX/APPX packages AND classic installers (installer pipeline already supports them)
    $validExts = @('.appx','.appxbundle','.msix','.msixbundle','.exe','.msi')
    $addedCount = 0

    foreach ($dp in $Paths) {
        if ([string]::IsNullOrWhiteSpace($dp)) { continue }
        if (Test-Path $dp -PathType Container) {
            # Folder — find all valid files inside (recursive)
            $folderFiles = Get-ChildItem -Path $dp -Recurse -File -ErrorAction SilentlyContinue |
                Where-Object { $validExts -contains $_.Extension.ToLower() }
            foreach ($f in $folderFiles) {
                $dest = Join-Path $stagingDir $f.Name
                if (-not (Test-Path $dest)) {
                    Copy-Item $f.FullName $dest -Force -ErrorAction SilentlyContinue
                }
            }
        } elseif (Test-Path $dp -PathType Leaf) {
            $ext = [System.IO.Path]::GetExtension($dp).ToLower()
            if ($validExts -contains $ext) {
                $dest = Join-Path $stagingDir ([System.IO.Path]::GetFileName($dp))
                if (-not (Test-Path $dest)) {
                    Copy-Item $dp $dest -Force -ErrorAction SilentlyContinue
                }
            }
        }
    }

    # Scan staging folder for valid files
    $stagedFiles = Get-ChildItem -Path $stagingDir -File -ErrorAction SilentlyContinue |
        Where-Object { $validExts -contains $_.Extension.ToLower() }
    if ($stagedFiles.Count -eq 0) {
        Show-Toast -Message (T 'StatusDropNone') -Type "Info"
        # Only wipe the staging dir if WE created it in this call (no existing dropped folder before)
        if (-not $script:droppedPackageFolder) {
            Remove-Item $stagingDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        $statusLabel.Text = T 'StatusReady'
        return 0
    }

    # Classify: bundles = main, single = dep (only applies to MSIX/APPX — EXE/MSI are always main)
    $bundles = @($stagedFiles | Where-Object { $_.Name -match '\.(appxbundle|msixbundle)$' })

    foreach ($file in $stagedFiles) {
        # Skip if already in listView
        $exists = $listView.Items | Where-Object { $_.Text -eq $file.Name }
        if ($exists) { continue }

        # Try to read manifest for name/version (MSIX/APPX only)
        $pkgVer = "-"
        if ($file.Extension.ToLower() -match '^\.(appx|appxbundle|msix|msixbundle)$') {
            try {
                Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
                $zip = [System.IO.Compression.ZipFile]::OpenRead($file.FullName)
                $mEntry = $zip.Entries | Where-Object {
                    $_.FullName -eq 'AppxBundleManifest.xml' -or
                    $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml' -or
                    $_.FullName -eq 'AppxManifest.xml'
                } | Select-Object -First 1
                if ($mEntry) {
                    $rdr = New-Object System.IO.StreamReader($mEntry.Open())
                    $xmlContent = [xml]$rdr.ReadToEnd(); $rdr.Close()
                    $idNode = $xmlContent.SelectSingleNode("//*[local-name()='Identity']")
                    if ($idNode -and $idNode.GetAttribute("Version")) { $pkgVer = $idNode.GetAttribute("Version") }
                }
                $zip.Dispose()
            } catch { <# manifest read failed — keep defaults #> }
        }

        # Determine if this is a main package or dependency
        $isBundle = $file.Name -match '\.(appxbundle|msixbundle)$'
        $isInstaller = $file.Extension.ToLower() -match '^\.(exe|msi)$'
        $isDep    = (-not $isBundle) -and (-not $isInstaller) -and ($bundles.Count -gt 0)
        $sizeMB   = [Math]::Round($file.Length / 1MB, 2)
        $statusTxt = if ($isDep) { T 'StatusDropDep' } else { T 'StatusDropReady' }

        $lvi = New-Object System.Windows.Forms.ListViewItem($file.Name)
        $lvi.SubItems.Add($pkgVer)
        $lvi.SubItems.Add("$sizeMB MB")
        $lvi.SubItems.Add($statusTxt)
        $lvi.Checked  = $true
        $lvi.Tag      = [PSCustomObject]@{ DroppedFile=$file.FullName; LocalPath=$file.FullName; IsDep=$isDep }
        if ($isDep) {
            $lvi.ForeColor = [System.Drawing.Color]::DarkBlue
            $lvi.BackColor = [System.Drawing.Color]::FromArgb(235,245,255)
        } else {
            $lvi.ForeColor = [System.Drawing.Color]::DarkGreen
            $lvi.BackColor = [System.Drawing.Color]::FromArgb(235,255,235)
        }
        $listView.Items.Add($lvi) | Out-Null
        $addedCount++
    }

    if ($addedCount -gt 0) {
        $script:droppedPackageFolder = $stagingDir
        $script:lastPackagePath = $stagingDir  # so Invoke-Installation scans this folder
        $installAppsButton.Enabled = $true
        $statusLabel.Text = (T 'StatusDropAdded') -f $addedCount
    } else {
        $statusLabel.Text = T 'StatusReady'
    }
    $progressBar.Value = 100
    [System.Windows.Forms.Application]::DoEvents()
    return $addedCount
}

# Drop handlers are tiny wrappers that pull the paths out of the DragEventArgs
# and hand them to Add-PackagesFromPaths.
$dragEnterHandler = {
    param($sender, $e)
    if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
    } else {
        $e.Effect = [System.Windows.Forms.DragDropEffects]::None
    }
}

$dragDropHandler = {
    param($sender, $e)
    try {
        $droppedPaths = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($droppedPaths) { [void](Add-PackagesFromPaths -Paths $droppedPaths -SourceLabel 'drop') }
    } catch {
        Show-Toast -Message "Drop error: $($_.Exception.Message)" -Type "Error"
        $statusLabel.Text = T 'StatusReady'
    }
}

# Bind to the listView (the original target)
$listView.Add_DragEnter($dragEnterHandler)
$listView.Add_DragDrop($dragDropHandler)

# ALSO bind to the form so drops on empty areas of the window still work.
$form.Add_DragEnter($dragEnterHandler)
$form.Add_DragDrop($dragDropHandler)

# Refresh Install Apps button state based on current checked items:
# enabled only if AT LEAST ONE checked item has a confirmed file on disk.
# Call this after any check/uncheck or after fetch completes.
function Update-InstallAppsButtonState {
    # Enabled only when there is at least one checked item AND EVERY checked item
    # is confirmed on disk. If any checked item is missing, the button stays disabled.
    $checked = @($listView.CheckedItems)
    if ($checked.Count -eq 0) { $installAppsButton.Enabled = $false; return }
    $allOnDisk = $true
    foreach ($lvi in $checked) {
        $t = $lvi.Tag
        $onDisk = $false
        if ($t -and $t.LocalPath -and (Test-Path $t.LocalPath -ErrorAction SilentlyContinue)) { $onDisk = $true }
        elseif ($t -and $t.DroppedFile -and (Test-Path $t.DroppedFile -ErrorAction SilentlyContinue)) { $onDisk = $true }
        elseif ($script:lastPackagePath -and (Test-Path (Join-Path $script:lastPackagePath $lvi.Text))) { $onDisk = $true }
        if (-not $onDisk) { $allOnDisk = $false; break }
    }
    $installAppsButton.Enabled = $allOnDisk
}

$listView.Add_ItemChecked({
    param($sender, $e)
    $downloadButton.Enabled = ($listView.CheckedItems.Count -gt 0)
    # Update status text on check/uncheck
    if ($e.Item -and $e.Item.SubItems.Count -gt 3) {
        $t = $e.Item.Tag
        $isOnDisk = ($t -and $t.LocalPath -and (Test-Path $t.LocalPath -ErrorAction SilentlyContinue))
        if ($isOnDisk) {
            # Always show AlreadyExists regardless of check state
            $e.Item.SubItems[3].Text = T 'StatusAlreadyExists'
        } elseif ($e.Item.Checked) {
            $e.Item.SubItems[3].Text = T 'StatusSelected'
        } else {
            $hasUrl = ($t -is [PSCustomObject] -and $t.Url) -or ($t -is [string] -and $t)
            $e.Item.SubItems[3].Text = if ($hasUrl) { T 'StatusReadyToDownload' } else { T 'StatusReady' }
        }
    }
    # Dynamically toggle Install Apps button based on what is actually on disk
    Update-InstallAppsButtonState
})
$listView.Add_MouseClick({
    param($sender, $e)
    $hitTest = $sender.HitTest($e.X, $e.Y)
    if ($hitTest.Item -ne $null -and 
        $hitTest.Location -eq [System.Windows.Forms.ListViewHitTestLocations]::CheckBox) {
        $hitTest.Item.Checked = -not $hitTest.Item.Checked
    }
})

# Right-click context menu for listView
$ctxMenu = New-Object System.Windows.Forms.ContextMenuStrip
$ctxMenu.Font = New-Object System.Drawing.Font("Segoe UI", 9)

$ctxCopyName    = New-Object System.Windows.Forms.ToolStripMenuItem("Copy File Name")
$ctxCopyVersion = New-Object System.Windows.Forms.ToolStripMenuItem("Copy Version")
$ctxCopyUrl     = New-Object System.Windows.Forms.ToolStripMenuItem("Copy Download URL")
$ctxCopyStoreId = New-Object System.Windows.Forms.ToolStripMenuItem("Copy Store ID")
$ctxSep1        = New-Object System.Windows.Forms.ToolStripSeparator
$ctxSelectVersion = New-Object System.Windows.Forms.ToolStripMenuItem("Select Version to Download...")
$ctxFileInfo    = New-Object System.Windows.Forms.ToolStripMenuItem("File Information...")
$ctxOpenUrl     = New-Object System.Windows.Forms.ToolStripMenuItem("Open URL in Browser")
$ctxOpenStore   = New-Object System.Windows.Forms.ToolStripMenuItem("Open in Microsoft Store")
$ctxSep2        = New-Object System.Windows.Forms.ToolStripSeparator
$ctxSelectItem  = New-Object System.Windows.Forms.ToolStripMenuItem("Select / Deselect")
$ctxMenu.Items.AddRange(@($ctxCopyName,$ctxCopyVersion,$ctxCopyUrl,$ctxCopyStoreId,$ctxSep1,$ctxSelectVersion,$ctxFileInfo,$ctxOpenUrl,$ctxOpenStore,$ctxSep2,$ctxSelectItem))

$script:ctxTargetItem = $null
$listView.Add_MouseDown({
    param($s,$e)
    if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
        $hit = $s.HitTest($e.X,$e.Y)
        if ($hit.Item) { $script:ctxTargetItem = $hit.Item; $hit.Item.Selected = $true }
        else { $script:ctxTargetItem = $null }
    }
})

$ctxCopyName.Add_Click({
    if ($script:ctxTargetItem) { [System.Windows.Forms.Clipboard]::SetText($script:ctxTargetItem.Text) }
})
$ctxCopyVersion.Add_Click({
    if ($script:ctxTargetItem) { [System.Windows.Forms.Clipboard]::SetText($script:ctxTargetItem.SubItems[1].Text) }
})
$ctxCopyUrl.Add_Click({
    if ($script:ctxTargetItem -and $script:ctxTargetItem.Tag) {
        $u = if ($script:ctxTargetItem.Tag.Url) { $script:ctxTargetItem.Tag.Url } else { [string]$script:ctxTargetItem.Tag }
        [System.Windows.Forms.Clipboard]::SetText($u)
    }
})
$ctxCopyStoreId.Add_Click({
    if ($script:ctxTargetItem -and $script:ctxTargetItem.Tag) {
        $sr  = if ($script:ctxTargetItem.Tag.StoreRef)  { $script:ctxTargetItem.Tag.StoreRef }  else { "" }
        $su  = if ($script:ctxTargetItem.Tag.SourceUrl) { $script:ctxTargetItem.Tag.SourceUrl } else { "" }
        $res = Resolve-StoreProductId -StoreRef $sr -SourceUrl $su
        if ($res.Id -and $res.Id -ne "N/A") {
            [System.Windows.Forms.Clipboard]::SetText($res.Id)
            Show-Toast -Message "Product ID kopyalandı: $($res.Id)" -Type "Info"
        } else {
            Show-Toast -Message "Product ID bulunamadı." -Type "Info"
        }
    }
})
$ctxOpenStore.Add_Click({
    if ($script:ctxTargetItem -and $script:ctxTargetItem.Tag) {
        $sr  = if ($script:ctxTargetItem.Tag.StoreRef)  { $script:ctxTargetItem.Tag.StoreRef }  else { "" }
        $su  = if ($script:ctxTargetItem.Tag.SourceUrl) { $script:ctxTargetItem.Tag.SourceUrl } else { "" }
        $res = Resolve-StoreProductId -StoreRef $sr -SourceUrl $su
        if ($res.Id -and $res.Id -ne "N/A") {
            Start-Process "ms-windows-store://pdp/?productid=$($res.Id)"
        } elseif ($sr -and $sr -notmatch '^https?://') {
            Start-Process "ms-windows-store://search/?query=$($sr.Split('_')[0])"
        } else {
            Start-Process "ms-windows-store://home"
        }
    }
})

$ctxSelectVersion.Add_Click({
    if (-not $script:ctxTargetItem) { return }
    $basePkg = ($script:ctxTargetItem.Text -split '_')[0]
    if (-not $script:allVersionsByPkg -or -not $script:allVersionsByPkg.ContainsKey($basePkg)) {
        Show-Toast -Message (T 'VpNoData') -Type "Info"
        return
    }
    $versions = $script:allVersionsByPkg[$basePkg]

    # Build version picker form
    $vForm = New-Object System.Windows.Forms.Form
    $vForm.Text = "Select Version - $basePkg"
    $vForm.Size = New-Object System.Drawing.Size(560, 320)
    $vForm.StartPosition = "CenterParent"
    $vForm.FormBorderStyle = "FixedDialog"
    $vForm.MaximizeBox = $false
    $vForm.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $vList = New-Object System.Windows.Forms.ListView
    $vList.SetBounds(10, 10, 520, 220)
    $vList.View = "Details"
    $vList.FullRowSelect = $true
    $vList.MultiSelect = $false
    $vList.Columns.Add("Version", 120) | Out-Null
    $vList.Columns.Add("File Name", 260) | Out-Null
    $vList.Columns.Add("Category", 100) | Out-Null
    foreach ($v in $versions) {
        $vItem = New-Object System.Windows.Forms.ListViewItem($v.Version.ToString())
        $vItem.SubItems.Add($v.FileName)
        $vItem.SubItems.Add($v.Category)
        $vItem.Tag = $v
        if ($v.Category -eq "Latest") { $vItem.BackColor = [System.Drawing.Color]::FromArgb(235,255,235) }
        elseif ($v.Category -eq "Older") { $vItem.ForeColor = [System.Drawing.Color]::Gray }
        $vList.Items.Add($vItem) | Out-Null
    }
    $vForm.Controls.Add($vList)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "Select This Version"
    $btnOk.DialogResult = "OK"
    $btnOk.SetBounds(340, 245, 140, 28)
    $vForm.Controls.Add($btnOk)
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Cancel"
    $btnCancel.DialogResult = "Cancel"
    $btnCancel.SetBounds(450, 245, 80, 28)
    $vForm.Controls.Add($btnCancel)
    $vForm.AcceptButton = $btnOk

    if ($vForm.ShowDialog() -eq "OK" -and $vList.SelectedItems.Count -gt 0) {
        $chosen = $vList.SelectedItems[0].Tag
        # Update the item in listView with chosen version
        $script:ctxTargetItem.Text = $chosen.FileName
        $script:ctxTargetItem.SubItems[1].Text = $chosen.Version.ToString()
        $script:ctxTargetItem.Tag = [PSCustomObject]@{ Url=$chosen.Url; StoreRef=$basePkg; SourceUrl=($script:ctxTargetItem.Tag.SourceUrl) }
        $script:ctxTargetItem.Checked = $true
        $script:ctxTargetItem.SubItems[3].Text = T 'StatusSelected'
    }
})
$ctxOpenUrl.Add_Click({
    if ($script:ctxTargetItem -and $script:ctxTargetItem.Tag) {
        $u = if ($script:ctxTargetItem.Tag.Url) { $script:ctxTargetItem.Tag.Url } else { [string]$script:ctxTargetItem.Tag }
        Start-Process $u
    }
})
$ctxSelectItem.Add_Click({
    if ($script:ctxTargetItem) { $script:ctxTargetItem.Checked = -not $script:ctxTargetItem.Checked }
})
$ctxFileInfo.Add_Click({
    if (-not $script:ctxTargetItem) { return }
    $item = $script:ctxTargetItem
    $fn   = $item.Text
    $url  = if ($item.Tag -and $item.Tag.Url) { $item.Tag.Url } elseif ($item.Tag -is [string] -and $item.Tag) { [string]$item.Tag } else { "N/A" }
    $parts = $fn -split '_'
    $pkgName = $parts[0]
    $arch = if ($fn -match '_x64_') { "x64" } elseif ($fn -match '_x86_') { "x86" } elseif ($fn -match '_ARM64_') { "ARM64" } elseif ($fn -match '_neutral_') { "Neutral" } else { "Unknown" }
    $ext = [System.IO.Path]::GetExtension($fn).TrimStart('.').ToUpper()
    $pkgType = switch ($ext) { "MSIXBUNDLE"{"MSIX Bundle"} "APPXBUNDLE"{"AppX Bundle"} "MSIX"{"MSIX Package"} "APPX"{"AppX Package"} default{$ext} }
    # Determine Product ID — use SourceUrl (fetch URL) as primary source
    $storeRef  = if ($script:ctxTargetItem.Tag -and $script:ctxTargetItem.Tag.StoreRef)  { $script:ctxTargetItem.Tag.StoreRef }  else { "" }
    $sourceUrl = if ($script:ctxTargetItem.Tag -and $script:ctxTargetItem.Tag.SourceUrl) { $script:ctxTargetItem.Tag.SourceUrl } else { "" }
    $storeIdResult = Resolve-StoreProductId -StoreRef $storeRef -SourceUrl $sourceUrl
    $storeId    = $storeIdResult.Id
    $categoryId = if ($storeIdResult.CategoryId) { $storeIdResult.CategoryId } else { "" }
    # Extra display field: the PackageFamilyName (always available when we know it)
    $displayPFN = if ($storeRef -and $storeRef -notmatch '^https?://' -and $storeRef -match '_') { $storeRef } else { "" }

    # ─── Try to locate a local copy of this package for manifest analysis ───
    # Search typical download folders (script:lastPackagePath / script:droppedPackageFolder / Tag.DroppedFile)
    $localFile = $null
    if ($item.Tag -and $item.Tag.LocalPath -and (Test-Path $item.Tag.LocalPath)) {
        # LocalPath set at fetch time (file already existed) or after download
        $localFile = $item.Tag.LocalPath
    } elseif ($item.Tag -is [string] -and $item.Tag -and (Test-Path $item.Tag)) {
        $localFile = $item.Tag
    } elseif ($item.Tag -and $item.Tag.DroppedFile -and (Test-Path $item.Tag.DroppedFile)) {
        $localFile = $item.Tag.DroppedFile
    } elseif ($script:lastPackagePath -and (Test-Path (Join-Path $script:lastPackagePath $fn))) {
        $localFile = Join-Path $script:lastPackagePath $fn
    } elseif ($script:droppedPackageFolder -and (Test-Path (Join-Path $script:droppedPackageFolder $fn))) {
        $localFile = Join-Path $script:droppedPackageFolder $fn
    }

    # Build Windows build → display name map for friendlier output
    $buildMap = @{
        '10240'='Windows 10 1507';   '10586'='Windows 10 1511';   '14393'='Windows 10 1607';
        '15063'='Windows 10 1703';   '16299'='Windows 10 1709';   '17134'='Windows 10 1803';
        '17763'='Windows 10 1809';   '18362'='Windows 10 1903';   '18363'='Windows 10 1909';
        '19041'='Windows 10 2004';   '19042'='Windows 10 20H2';   '19043'='Windows 10 21H1';
        '19044'='Windows 10 21H2';   '19045'='Windows 10 22H2';
        '22000'='Windows 11 21H2';   '22621'='Windows 11 22H2';   '22631'='Windows 11 23H2';
        '26100'='Windows 11 24H2'
    }
    function Get-BuildDisplayName {
        param($minVer)
        if ([string]::IsNullOrEmpty($minVer) -or $minVer -eq "Unknown") { return "Unknown" }
        # MinVersion looks like 10.0.22000.0 — we want the 3rd segment (build)
        $bld = ($minVer -split '\.')[2]
        $friendly = $buildMap[$bld]
        if ($friendly) { return "build $bld  ($friendly)" } else { return "build $bld" }
    }

    $manifestInfo  = $null
    $analysisError = $null
    if ($localFile) {
        try {
            $fi = Get-Item $localFile
            $manifestInfo = Get-PackageManifestInfo -PackageFile $fi
        } catch { $analysisError = $_.Exception.Message }
    }

    # ─── Build display text ───────────────────────────────────────────
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("PACKAGE")
    [void]$sb.AppendLine(("  File         : {0}" -f $fn))
    [void]$sb.AppendLine(("  Package      : {0}" -f $pkgName))
    [void]$sb.AppendLine(("  Version      : {0}" -f $item.SubItems[1].Text))
    [void]$sb.AppendLine(("  Architecture : {0}" -f $arch))
    [void]$sb.AppendLine(("  Type         : {0}" -f $pkgType))
    [void]$sb.AppendLine(("  Size         : {0}" -f $item.SubItems[2].Text))
    [void]$sb.AppendLine(("  Status       : {0}" -f $item.SubItems[3].Text))
    [void]$sb.AppendLine(("  Product ID   : {0}" -f $storeId))
    if (-not [string]::IsNullOrWhiteSpace($categoryId)) {
        [void]$sb.AppendLine(("  Category ID  : {0}" -f $categoryId))
    }
    if ($displayPFN) {
        [void]$sb.AppendLine(("  Package PFN  : {0}" -f $displayPFN))
    }
    [void]$sb.AppendLine("")

    if ($manifestInfo) {
        [void]$sb.AppendLine("COMPATIBILITY")
        $minV = $manifestInfo.MinOSVersion
        [void]$sb.AppendLine(("  Min OS Ver   : {0}" -f $minV))
        [void]$sb.AppendLine(("  Min Build    : {0}" -f (Get-BuildDisplayName $minV)))
        # Current OS build comparison
        try {
            $curBuild = [System.Environment]::OSVersion.Version.Build
            [void]$sb.AppendLine(("  Current Build: {0}" -f $curBuild))
            if ($minV -and $minV -ne "Unknown") {
                $reqBuild = [int](($minV -split '\.')[2])
                $compat = if ($curBuild -ge $reqBuild) { "YES — compatible" } else { "NO — needs newer Windows" }
                [void]$sb.AppendLine(("  Compatible   : {0}" -f $compat))
            }
        } catch {}
        [void]$sb.AppendLine("")

        [void]$sb.AppendLine("DEPENDENCIES")
        if ($manifestInfo.Dependencies -and $manifestInfo.Dependencies.Count -gt 0) {
            foreach ($d in $manifestInfo.Dependencies) {
                [void]$sb.AppendLine(("  - {0}" -f $d.Name))
                if ($d.MinVersion) { [void]$sb.AppendLine(("      MinVersion: {0}" -f $d.MinVersion)) }
                # Check if this dependency is already installed
                try {
                    $inst = Get-AppxPackage -Name $d.Name -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($inst) {
                        $ok = $false
                        try { $ok = [version]$inst.Version -ge [version]$d.MinVersion } catch {}
                        $status = if ($ok) { "INSTALLED v$($inst.Version) — OK" } else { "INSTALLED v$($inst.Version) — older than required" }
                        [void]$sb.AppendLine(("      Status    : {0}" -f $status))
                    } else {
                        [void]$sb.AppendLine("      Status    : NOT INSTALLED")
                    }
                } catch {}
            }
        } else {
            [void]$sb.AppendLine("  (none declared)")
        }
        [void]$sb.AppendLine("")
    } elseif ($analysisError) {
        [void]$sb.AppendLine("COMPATIBILITY / DEPENDENCIES")
        [void]$sb.AppendLine(("  Could not read manifest: {0}" -f $analysisError))
        [void]$sb.AppendLine("")
    } else {
        [void]$sb.AppendLine("COMPATIBILITY / DEPENDENCIES")
        [void]$sb.AppendLine("  Package is not yet downloaded. Download the package first,")
        [void]$sb.AppendLine("  then reopen this dialog to see min build and dependencies.")
        [void]$sb.AppendLine("")
    }

    [void]$sb.AppendLine("DOWNLOAD URL")
    [void]$sb.AppendLine(("  {0}" -f $url))

    $info = $sb.ToString()

    # ─── Dialog ───────────────────────────────────────────────────────
    $inf = New-Object System.Windows.Forms.Form
    $inf.Text = T 'FiTitle'; $inf.Size = $form.Size # Ana pencere boyutuyla eşitle
    $inf.StartPosition = "CenterParent"; $inf.FormBorderStyle = "FixedSingle"
    $inf.MinimizeBox = $false
    $inf.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $inf.MinimumSize = New-Object System.Drawing.Size(520, 360)

    # Remove the DOWNLOAD URL section from $info (we'll show it separately below)
    $infoMain = ($info -replace '(?s)\s*DOWNLOAD URL.*$', '').TrimEnd()

    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true; $tb.ReadOnly = $true; $tb.ScrollBars = "Both"; $tb.WordWrap = $false
    $tb.SetBounds(10, 10, ($inf.ClientSize.Width - 20), ($inf.ClientSize.Height - 140))
    $tb.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right -bor [System.Windows.Forms.AnchorStyles]::Bottom
    $tb.Font = New-Object System.Drawing.Font("Consolas", 9)
    $tb.Text = $infoMain
    $inf.Controls.Add($tb)

    # ─── Dedicated URL row ────────────────────────────────────────────
    $urlLabel = New-Object System.Windows.Forms.Label
    $urlLabel.Text = "Download URL:"
    $urlLabel.SetBounds(10, ($inf.ClientSize.Height - 122), 100, 18)
    $urlLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $inf.Controls.Add($urlLabel)

    $urlBox = New-Object System.Windows.Forms.TextBox
    $urlBox.ReadOnly = $true
    $urlBox.Text = $url
    $urlBox.Font = New-Object System.Drawing.Font("Consolas", 9)
    $urlBox.SetBounds(110, ($inf.ClientSize.Height - 125), ($inf.ClientSize.Width - 120), 22)
    $urlBox.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $urlBox.Add_GotFocus({ $urlBox.SelectAll() })    # one-click select-all for easy copy
    $urlBox.Add_Click({    $urlBox.SelectAll() })
    $inf.Controls.Add($urlBox)

    # ─── Bottom action buttons ────────────────────────────────────────
    $b1 = New-Object System.Windows.Forms.Button; $b1.Text = "Copy All";  $b1.SetBounds(10, ($inf.ClientSize.Height - 70), 90, 28)
    $b1.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $b1.Add_Click({ [System.Windows.Forms.Clipboard]::SetText($tb.Text + "`r`n`r`nDOWNLOAD URL`r`n  " + $url) })
    $inf.Controls.Add($b1)

    $b2 = New-Object System.Windows.Forms.Button; $b2.Text = "Copy URL"; $b2.SetBounds(110, ($inf.ClientSize.Height - 70), 90, 28)
    $b2.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $b2.Add_Click({ [System.Windows.Forms.Clipboard]::SetText($url) })
    $inf.Controls.Add($b2)

    $b4 = New-Object System.Windows.Forms.Button; $b4.Text = "Open URL"; $b4.SetBounds(210, ($inf.ClientSize.Height - 70), 90, 28)
    $b4.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $b4.Add_Click({ if ($url -and $url -ne 'N/A') { try { Start-Process $url } catch {} } })
    $inf.Controls.Add($b4)

    $b3 = New-Object System.Windows.Forms.Button; $b3.Text = "Close"; $b3.DialogResult = "OK"; $b3.SetBounds(($inf.ClientSize.Width - 100), ($inf.ClientSize.Height - 70), 90, 28)
    $b3.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
    $inf.Controls.Add($b3); $inf.AcceptButton = $b3; $inf.CancelButton = $b3

    $inf.ShowDialog($form) | Out-Null
})

$listView.ContextMenuStrip = $ctxMenu

$form.Controls.Add($listView)

# ═══════════════════════════════════════════════════════════════════════
# COMPACT BOTTOM BAR
# ═══════════════════════════════════════════════════════════════════════

# Small Select/Deselect buttons on same row as progress (left side)
$selectAllButton = New-Object System.Windows.Forms.Button
$selectAllButton.Location = New-Object System.Drawing.Point(10, 410)
$selectAllButton.Size = New-Object System.Drawing.Size(90, 24)
$selectAllButton.Text = "Select All"
$selectAllButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$selectAllButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($selectAllButton)

$deselectAllButton = New-Object System.Windows.Forms.Button
$deselectAllButton.Location = New-Object System.Drawing.Point(105, 410)
$deselectAllButton.Size = New-Object System.Drawing.Size(105, 24)
$deselectAllButton.Text = "Deselect All"
$deselectAllButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$deselectAllButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
$form.Controls.Add($deselectAllButton)

# Browse Packages button — sits immediately to the LEFT of Reset.
# This is the manual fallback for users whose drag-and-drop doesn't work
# (e.g. when the script is running elevated on a system where UIPI blocks
# Explorer drops). It opens a multi-select file picker, then funnels the
# selection through the same Add-PackagesFromPaths pipeline as drag-drop.
$browsePkgButton = New-Object System.Windows.Forms.Button
$browsePkgButton.Location = New-Object System.Drawing.Point(510, 410)
$browsePkgButton.Size = New-Object System.Drawing.Size(95, 24)
$browsePkgButton.Text = T 'BtnBrowsePkg'
$browsePkgButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$browsePkgButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($browsePkgButton)

$browsePkgButton.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Title = "Select installer packages to add to the list"
    $ofd.Filter = "Installer packages (*.msixbundle;*.appxbundle;*.msix;*.appx;*.exe;*.msi)|*.msixbundle;*.appxbundle;*.msix;*.appx;*.exe;*.msi|MSIX/APPX (*.msixbundle;*.appxbundle;*.msix;*.appx)|*.msixbundle;*.appxbundle;*.msix;*.appx|Classic installers (*.exe;*.msi)|*.exe;*.msi|All files (*.*)|*.*"
    $ofd.Multiselect = $true
    $ofd.CheckFileExists = $true
    if ($ofd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        if ($ofd.FileNames -and $ofd.FileNames.Count -gt 0) {
            [void](Add-PackagesFromPaths -Paths $ofd.FileNames -SourceLabel 'browse')
        }
    }
})

# Reset button positioned at the right end of the same row (compact)
$resetButton = New-Object System.Windows.Forms.Button
$resetButton.Location = New-Object System.Drawing.Point(610, 410)
$resetButton.Size = New-Object System.Drawing.Size(90, 24)
$resetButton.Text = "Reset"
$resetButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$resetButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($resetButton)

# Progress bar - thin, below select/deselect row
$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(10, 440)
$progressBar.Size = New-Object System.Drawing.Size(690, 14)
$progressBar.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($progressBar)

# Status label - single line below progress
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Location = New-Object System.Drawing.Point(10, 458)
$statusLabel.Size = New-Object System.Drawing.Size(690, 18)
$statusLabel.Text = T 'StatusReady'
$statusLabel.Font = New-Object System.Drawing.Font("Segoe UI", 8)
$statusLabel.ForeColor = [System.Drawing.SystemColors]::GrayText
$statusLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($statusLabel)

# ─── Main action buttons: single row (Download | Install | Open Folder) ───
$downloadButton = New-Object System.Windows.Forms.Button
$downloadButton.Location = New-Object System.Drawing.Point(10, 482)
$downloadButton.Size = New-Object System.Drawing.Size(226, 30)
$downloadButton.Text = "Download Selected"
$downloadButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$downloadButton.Enabled = $false
$downloadButton.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$downloadButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($downloadButton)

$installAppsButton = New-Object System.Windows.Forms.Button
$installAppsButton.Location = New-Object System.Drawing.Point(242, 482)
$installAppsButton.Size = New-Object System.Drawing.Size(226, 30)
$installAppsButton.Text = T 'BtnInstallApps'
$installAppsButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$installAppsButton.Enabled = $false
$installAppsButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($installAppsButton)

$installButton = New-Object System.Windows.Forms.Button
$installButton.Location = New-Object System.Drawing.Point(474, 482)
$installButton.Size = New-Object System.Drawing.Size(226, 30)
$installButton.Text = "Open Download Folder"
$installButton.Cursor = [System.Windows.Forms.Cursors]::Hand
$installButton.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($installButton)

# Data definitions
$PackageList = ConvertFrom-Csv @'
Identity,Family
5319275A.WhatsAppDesktop, https://apps.microsoft.com/detail/9NKSQGP7F2NH
AppControl Manager, https://apps.microsoft.com/detail/9PNG1JDDTGP8
AMD.AMDRadeonSoftware, https://apps.microsoft.com/detail/9NZ1BJQN6BHL
Amazon.AmazonAppstore, https://apps.microsoft.com/detail/9NJHK44TTKSX
Blender, https://apps.microsoft.com/detail/9PP3C07GTVRH
Blender 3.6 LTS, https://apps.microsoft.com/detail/9PF6NVNS3F0P
Canonical.Ubuntu, https://apps.microsoft.com/detail/9PDXG5F8SCM2
Canonical.Ubuntu18.04, https://apps.microsoft.com/detail/9PN20MSR04DW
Canonical.Ubuntu20.04LTS, https://apps.microsoft.com/detail/9N6SVWS3RX71
Canonical.Ubuntu22.04LTS, https://apps.microsoft.com/detail/9PN7T3JFPRC6
Canonical.Ubuntu24.04LTS, https://apps.microsoft.com/detail/9NZ3KL0Z9NFR
Clipchamp.Clipchamp, https://apps.microsoft.com/detail/9P1J8S7CCWWT
CrystalDiskInfo, https://apps.microsoft.com/detail/XP8K4RGX25G3GM
Debian.DebianGNULinux, https://apps.microsoft.com/detail/9MSVKQC78PK6
GIMP, https://apps.microsoft.com/detail/9pnsjclxdz0v
GitHub Repo Downloader, https://apps.microsoft.com/detail/9nxp5h39xz49
Intel® Graphics Command Center, https://apps.microsoft.com/detail/9PLFNLNT3G5G
Intel® Graphics Command Center (Beta), https://apps.microsoft.com/detail/9NMR79ZTJFTC
Intel® Graphics Software, https://apps.microsoft.com/detail/9P8K5G2MWW6Z
IrfanView, https://apps.microsoft.com/detail/9nl0r0jnnzm0
IrfanView64, https://apps.microsoft.com/detail/9pjz3btl5pv6
Microsoft.AV1VideoExtension, https://apps.microsoft.com/detail/9MVZQVXJBQ9V
Microsoft.BingNews, https://apps.microsoft.com/detail/9WZDNCRFHVFW
Microsoft.BingTranslator, https://apps.microsoft.com/detail/9WZDNCRFJ3PG
Microsoft.BingWeather, https://apps.microsoft.com/detail/9WZDNCRFJ3Q2
Microsoft.Copilot, https://apps.microsoft.com/detail/XP9CXNGPPJ97XX
Microsoft.Cortana, https://apps.microsoft.com/detail/9nblggh4nns1
Microsoft.D3DMappingLayers, https://apps.microsoft.com/detail/9NQPSL29BFFF
Microsoft.DesktopAppInstaller, https://apps.microsoft.com/detail/9NBLGGH4NNS1
Microsoft.DirectXRuntime, Microsoft.DirectXRuntime_8wekyb3d8bbwe
Microsoft.GamingServices, https://apps.microsoft.com/detail/9MWPM2CQNLHN
Microsoft.Getstarted, https://apps.microsoft.com/detail/9P7BP5VNWKX5
Microsoft.HEIFImageExtension, https://apps.microsoft.com/detail/9PMMSR1CGPWG
Microsoft.HEVCVideoExtension, https://apps.microsoft.com/detail/9N4WGH0Z6VHQ
Microsoft.Microsoft3DViewer, https://apps.microsoft.com/detail/9NBLGGH42THS
Microsoft.MicrosoftFamily, https://apps.microsoft.com/detail/9NBLGGH4RRL1
Microsoft.MicrosoftJournal, https://apps.microsoft.com/detail/9N318R854RHH
Microsoft.MicrosoftOfficeHub, https://apps.microsoft.com/detail/9WZDNCRD29V9
Microsoft.MicrosoftOneDrive, https://apps.microsoft.com/detail/9WZDNCRFJ1P3
Microsoft.MicrosoftPCManager, https://apps.microsoft.com/detail/9PM860492SZD
Microsoft.MicrosoftSolitaireCollection, https://apps.microsoft.com/detail/9WZDNCRFHWD2
Microsoft.MicrosoftStickyNotes, https://apps.microsoft.com/detail/9NBLGGH4QGHW
Microsoft.MinecraftEducation, https://apps.microsoft.com/detail/9NBLGGH4R2R6
Microsoft.MixedReality.Portal, https://apps.microsoft.com/detail/9NG1H8B3ZC7M
Microsoft.MPEG2VideoExtension, https://apps.microsoft.com/detail/9N95Q1ZZPMH4
Microsoft.MSPaint, https://apps.microsoft.com/detail/9PCFS5B6T72H
Microsoft.Office.Excel, https://apps.microsoft.com/detail/9WZDNCRFJBH3
Microsoft.Office.OneNote, https://apps.microsoft.com/detail/9WZDNCRFHVJL
Microsoft.Office.PowerPoint, https://apps.microsoft.com/detail/9WZDNCRFJBH1
Microsoft.Office.Word, https://apps.microsoft.com/detail/9WZDNCRFJB9S
Microsoft.OutlookForWindows, https://apps.microsoft.com/detail/9NRX63209R7B
Microsoft.Paint, Microsoft.Paint_8wekyb3d8bbwe
Microsoft.PhotosLegacy, https://apps.microsoft.com/detail/9NV2L4XVMCXM
Microsoft.PowerAutomateDesktop, https://apps.microsoft.com/detail/9NFTCH6J7FHV
Microsoft.PowerShell, https://apps.microsoft.com/detail/9MZ1SNWT0N5D
Microsoft.PowerToys, https://apps.microsoft.com/detail/XP89DCGQ3K6VLD
Microsoft.QuickAssist, https://apps.microsoft.com/detail/9P7BP5VNWKX5
Microsoft.RawImageExtension, https://apps.microsoft.com/detail/9NCTDW2W1BH8
Microsoft.RemoteDesktop, https://apps.microsoft.com/detail/9WZDNCRFJ3PS
Microsoft.ScreenSketch, https://apps.microsoft.com/detail/9MZ95KL8MR0L
Microsoft.Services.Store.Engagement, Microsoft.Services.Store.Engagement_8wekyb3d8bbwe
Microsoft.SkypeApp, https://apps.microsoft.com/detail/9WZDNCRFJ364
Microsoft.StorePurchaseApp, https://apps.microsoft.com/detail/9NBLGGH4LS1F
Microsoft.SysinternalsSuite, https://apps.microsoft.com/detail/9P7KNL5RWT25
Microsoft.Teams, https://apps.microsoft.com/detail/XP8BT8DW290MPQ
Microsoft.Todos, https://apps.microsoft.com/detail/9NBLGGH5R558
Microsoft.VP9VideoExtensions, https://apps.microsoft.com/detail/9N4D0MSMP0PT
Microsoft.VisualStudioCode, https://apps.microsoft.com/detail/XP9KHM4BK9FZ7Q
Microsoft.WebMediaExtensions, https://apps.microsoft.com/detail/9N5TDP8VCMHS
Microsoft.WebpImageExtension, https://apps.microsoft.com/detail/9PG2DK419DRG
Microsoft.Whiteboard, https://apps.microsoft.com/detail/9MSPC6MP8FM4
Microsoft.WinDbg, https://apps.microsoft.com/detail/9PGJGD53TN86
Microsoft.WindowsAlarms, https://apps.microsoft.com/detail/9WZDNCRFJ3PR
Microsoft.WindowsCalculator, https://apps.microsoft.com/detail/9WZDNCRFHVN5
Microsoft.WindowsCamera, https://apps.microsoft.com/detail/9WZDNCRFJBBG
Microsoft.Windows.Client.WebExperience, https://apps.microsoft.com/detail/9MSSGKG348SP
Microsoft.WindowsCommunicationsApps, https://apps.microsoft.com/detail/9WZDNCRFHVQM
Microsoft.WindowsConfigurationDesigner, https://apps.microsoft.com/detail/9NBLGGH4TX22
Microsoft.WindowsDefenderApplicationGuard, Microsoft.WindowsDefenderApplicationGuard_8wekyb3d8bbwe
Microsoft.WindowsDevHome, https://apps.microsoft.com/detail/9N8MHTPHNGVV
Microsoft.WindowsFeedbackHub, https://apps.microsoft.com/detail/9NBLGGH4R32N
Microsoft.WindowsHDRCalibration, https://apps.microsoft.com/detail/9N7F2SM5D1LR
Microsoft.WindowsNotepad, https://apps.microsoft.com/detail/9MSMLRH6LZF3
Microsoft.WindowsPhotos, https://apps.microsoft.com/detail/9WZDNCRFJBH4
Microsoft.WindowsScan, https://apps.microsoft.com/detail/9WZDNCRFJ3PV
Microsoft.WindowsSoundRecorder, https://apps.microsoft.com/detail/9WZDNCRFJ3P2
Microsoft.WindowsStore, https://apps.microsoft.com/detail/9WZDNCRFJBMP
Microsoft.WindowsSubsystemForAndroid, https://apps.microsoft.com/detail/9NJHK44TTKSX
Microsoft.WindowsSubsystemforLinux, https://apps.microsoft.com/detail/9P98Z79N76M8
Microsoft.WindowsTerminal, https://apps.microsoft.com/detail/9N0DX20HK701
Microsoft.Xbox.TCUI, https://apps.microsoft.com/detail/9NBLGGH5QR90
Microsoft.XboxApp, https://apps.microsoft.com/detail/9MV0B5HZVK9Z
Microsoft.XboxGamingOverlay, https://apps.microsoft.com/detail/9NZKPSTSNW4P
Microsoft.YourPhone, https://apps.microsoft.com/detail/9NMPJ99VJBWV
Microsoft.ZuneVideo, https://apps.microsoft.com/detail/9WZDNCRFJ3P2
Mozilla.Firefox, https://apps.microsoft.com/detail/9NZVDKPMR9RD?hl
Netflix, https://apps.microsoft.com/detail/9wzdncrfj3tj
NVIDIA.NVIDIAControlPanel, https://apps.microsoft.com/detail/9NF8H0H7WMLT
PuTTY, https://apps.microsoft.com/detail/XPFNZKSKLBP7RJ
Python Install Manager, https://apps.microsoft.com/detail/9nq7512cxl7t
PythonSoftwareFoundation.Python.3.11, https://apps.microsoft.com/detail/9NRWMJP3717K
PythonSoftwareFoundation.Python.3.12, https://apps.microsoft.com/detail/9ncvdn91xzqp
PythonSoftwareFoundation.Python.3.13, https://apps.microsoft.com/detail/9PNR1N2PRH88
Rufus, https://apps.microsoft.com/detail/9pc3h3v7q9ch
SpotifyAB.SpotifyMusic, https://apps.microsoft.com/detail/9NCBCSZSJRSB
Telegram Desktop, https://apps.microsoft.com/detail/9nztwsqntd0s
Telegram for Windows (Unigram), https://apps.microsoft.com/detail/9n97zckpd60q
VLC, https://apps.microsoft.com/detail/XPDM1ZW6815MQM
VLC UWP, https://apps.microsoft.com/detail/9NBLGGH4VVNH
Visual Studio Code - Insiders, https://apps.microsoft.com/detail/XP8LFCZM790F6B
Visual Studio Community, https://apps.microsoft.com/detail/XPDCFJDKLZJLP8
Zoom Workplace, https://apps.microsoft.com/detail/XP99J3KP4XZ4VV
'@

# Initialize package list
$PackageList | ForEach-Object {
    if (-not [string]::IsNullOrWhiteSpace($_.Identity)) {
        [void]$packageCombo.Items.Add($_.Identity)
    }
}

# Store response data
$script:lastResponse = $null

# Event Handlers
$packageCombo.Add_SelectedIndexChanged({
    if ($packageCombo.SelectedIndex -ne -1) {
        $productIdTextBox.Enabled = $false
        $productIdTextBox.Clear()
    }
    else {
        $productIdTextBox.Enabled = $true
    }
    # Remove blue selection highlight - restore normal colors
    $packageCombo.BackColor = [System.Drawing.SystemColors]::Window
    $packageCombo.ForeColor = [System.Drawing.SystemColors]::WindowText
})

# Also neutralize selection highlight on GotFocus/LostFocus
$packageCombo.Add_GotFocus({
    $packageCombo.BackColor = [System.Drawing.SystemColors]::Window
    $packageCombo.ForeColor = [System.Drawing.SystemColors]::WindowText
})
$packageCombo.Add_LostFocus({
    $packageCombo.BackColor = [System.Drawing.SystemColors]::Window
    $packageCombo.ForeColor = [System.Drawing.SystemColors]::WindowText
})

$productIdTextBox.Add_TextChanged({
    if ($productIdTextBox.Text.Length -gt 0) {
        $packageCombo.Enabled = $false
        $packageCombo.SelectedIndex = -1
    }
    else {
        $packageCombo.Enabled = $true
    }
})

$selectAllButton.Add_Click({
    $listView.Items | ForEach-Object {
        $_.Checked = $true
        $t = $_.Tag
        $isOnDisk = ($t -and $t.LocalPath -and (Test-Path $t.LocalPath -ErrorAction SilentlyContinue))
        $_.SubItems[3].Text = if ($isOnDisk) { T 'StatusAlreadyExists' } else { T 'StatusSelected' }
    }
    $downloadButton.Enabled = ($listView.CheckedItems.Count -gt 0)
    Update-InstallAppsButtonState
})
$deselectAllButton.Add_Click({
    $listView.Items | ForEach-Object {
        $_.Checked = $false
        $t = $_.Tag
        $isOnDisk = ($t -and $t.LocalPath -and (Test-Path $t.LocalPath -ErrorAction SilentlyContinue))
        $_.SubItems[3].Text = if ($isOnDisk) { T 'StatusAlreadyExists' } else { T 'StatusReadyToDownload' }
    }
    $downloadButton.Enabled = $false
    Update-InstallAppsButtonState
})
$script:cancelDownload = $false
$resetButton.Add_Click({
    if ($resetButton.Text -eq (T 'BtnCancelDownload')) {
        $script:cancelDownload = $true
        $resetButton.Text    = T 'BtnCancelling'
        $resetButton.Enabled = $false
        Update-ResetButtonWidth
    } else {
        Reset-Form
    }
})

$fetchButton.Add_Click({
    try {
        if ([string]::IsNullOrEmpty($packageCombo.Text) -and [string]::IsNullOrEmpty($productIdTextBox.Text)) {
            Show-Toast -Message (T 'ErrNoPackage') -Type "Warning"
            return
        }

        $script:lastPackagePath = $null
        if ($script:droppedPackageFolder -and (Test-Path $script:droppedPackageFolder)) {
            Remove-Item $script:droppedPackageFolder -Recurse -Force -ErrorAction SilentlyContinue
        }

        $script:droppedPackageFolder = $null
        $installAppsButton.Enabled = $false
        $downloadButton.Enabled = $false

        Set-UIBusy $true -Msg (T 'StatusFetching')
        $statusLabel.Text = (T 'StatusFetching')
        $progressBar.Value = 0

        Initialize-WebRequestConfig

        $inputs = if (-not [string]::IsNullOrEmpty($productIdTextBox.Text)) {
            @($productIdTextBox.Text.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        } else {
            @($packageCombo.Text)
        }

        [int]$totalLatest = 0
        [int]$totalDeps   = 0
        [int]$totalOld    = 0

        $listView.Items.Clear()
        $script:allVersionsByPkg = @{}

        foreach ($rawInput in $inputs) {
            try {
                $result = ""
                $storeUrl = ""
                $selectedPackage = $null

                $selectedArch = if ($archX64.Checked) { "x64" }
                                elseif ($archX86.Checked) { "x86" }
                                elseif ($archArm64.Checked) { "ARM64" }
                                else { "ARM" }

                $selectedRing = if ($ringRetail.Checked) { "Retail" }
                                elseif ($ringRP.Checked) { "RP" }
                                elseif ($ringWIF.Checked) { "WIF" }
                                else { "WIS" }

                $selectedPackage = $PackageList | Where-Object { $_.Identity -eq $rawInput }

                if (-not $selectedPackage) {
                    # Determine request type from dropdown
                    $chosenType = $inputTypeCombo.SelectedItem.ToString()

                    if ($chosenType -eq "URL" -or ($chosenType -eq "Auto" -and $rawInput -match '^https?://')) {
                        $result = Get-StorePackages -url $rawInput -type "url" -ring $selectedRing
                        $storeUrl = $rawInput

                    } elseif ($chosenType -eq "PackageFamilyName" -or ($chosenType -eq "Auto" -and $rawInput -match '^[A-Za-z0-9.\-]+_[A-Za-z0-9]+$')) {
                        $result = Get-StorePackages -url $rawInput -type "PackageFamilyName" -ring $selectedRing
                        $storeUrl = $rawInput

                    } elseif ($chosenType -eq "CategoryID") {
                        $storeUrl = "https://apps.microsoft.com/store/detail/$rawInput"
                        $result = Get-StorePackages -url $storeUrl -type "url" -ring $selectedRing

                    } elseif ($chosenType -eq "Auto" -and $rawInput -match '\.(appx|appxbundle|msix|msixbundle)$') {
                        $nameParts = ($rawInput -replace '\.(appx|appxbundle|msix|msixbundle)$','') -split '_'
                        $pfnName = $nameParts[0]
                        $pfnHash = ($nameParts | Select-Object -Last 1).Trim('~').Trim()
                        $storeUrl = "${pfnName}_${pfnHash}"
                        $result = Get-StorePackages -url $storeUrl -type "PackageFamilyName" -ring $selectedRing

                    } else {
                        # Auto fallback: try as CategoryID/ProductID
                        $storeUrl = "https://apps.microsoft.com/store/detail/$rawInput"
                        $result = Get-StorePackages -url $storeUrl -type "url" -ring $selectedRing
                    }

                } else {
                    $famVal = $selectedPackage.Family.Trim()
                    $storeUrl = $famVal
                    if ($famVal -match '^https?://') {
                        $result = Get-StorePackages -url $famVal -type "url" -ring $selectedRing
                    } else {
                        $result = Get-StorePackages -url $famVal -type "PackageFamilyName" -ring $selectedRing
                    }
                }

                if ([string]::IsNullOrEmpty($result)) {
                    $errItem = New-Object System.Windows.Forms.ListViewItem($rawInput)
                    $errItem.SubItems.Add("-")
                    $errItem.SubItems.Add("-")
                    $errItem.SubItems.Add("")
                    $errItem.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 235) # Açık Kırmızı Arka Plan
                    Update-ListViewStatus -Item $errItem -Status (T 'StatusNotFound') -Type "Error"
                    $listView.Items.Add($errItem) | Out-Null
                    continue
                }

                $script:lastResponse = [regex]::Matches($result, '<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')

                $script:currentPackageFamily = if (-not [string]::IsNullOrEmpty($productIdTextBox.Text)) {
                    if ($storeUrl -notmatch '^https?://' -and $storeUrl -match '_') { $storeUrl }
                    else { "url:$storeUrl" }
                } elseif ($selectedPackage) {
                    $selectedPackage.Family.Trim()
                } else { "" }

                if ($script:lastResponse.Count -eq 0) {
                    $errItem = New-Object System.Windows.Forms.ListViewItem($rawInput)
                    $errItem.SubItems.Add("-")
                    $errItem.SubItems.Add("-")
                    $errItem.SubItems.Add("")
                    $errItem.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 235) # Açık Kırmızı Arka Plan
                    Update-ListViewStatus -Item $errItem -Status (T 'StatusNotFound') -Type "Error"
                    $listView.Items.Add($errItem) | Out-Null
                    continue
                }

                $progressBar.Value = 50
                $statusLabel.Text = (T 'StatusProcessing')

                # Categorize: Latest / Dependency / Older (Referans betik mantığı)
                $mainCandidates = @{}
                $depCandidates  = @{}

                foreach ($link in $script:lastResponse) {
                    $fn  = $link.Groups[2].Value -replace '<[^>]*>', ''
                    $url = $link.Groups[1].Value
                    if ($fn -match 'BlockMap|\.eappx|\.emsix') { continue }
                    if ($fn -notmatch '\.(appx|appxbundle|msix|msixbundle)$') { continue }
                    
                    $parts = $fn -split '_'
                    if ($parts.Count -lt 2) { continue }
                    $baseName = $parts[0]
                    
                    # Versiyon ayıklama
                    $ver = [Version]"0.0.0.0"
                    if ($fn -match '_(\d+(?:\.\d+)+)_') { try { $ver = [Version]$Matches[1] } catch {} }
                    elseif ($parts.Count -ge 2) { try { $ver = [Version]$parts[1] } catch {} }

                    $isBundle  = $fn -match '\.(appxbundle|msixbundle)$'
                    $archMatch = ($fn -match $selectedArch) -or ($fn -match '_neutral_')
                    $isDep     = $baseName -match 'VCLibs|NET\.Native|WinJS|UI\.Xaml|WinAppRuntime|WindowsAppRuntime'
                    
                    $entry = [PSCustomObject]@{ FileName=$fn; Version=$ver; Url=$url; IsBundle=$isBundle; ArchMatch=$archMatch; BaseName=$baseName }
                    
                    if ($isDep) {
                        if (-not $depCandidates.ContainsKey($baseName)) { $depCandidates[$baseName] = [System.Collections.ArrayList]@() }
                        [void]$depCandidates[$baseName].Add($entry)
                    } else {
                        if (-not $mainCandidates.ContainsKey($baseName)) { $mainCandidates[$baseName] = [System.Collections.ArrayList]@() }
                        [void]$mainCandidates[$baseName].Add($entry)
                    }
                }

                $allItems = [System.Collections.ArrayList]@()
                foreach ($bn in $mainCandidates.Keys) {
                    $entries = $mainCandidates[$bn]

            # PowerShell 5.1 uyumluluğu için @() kullanarak diziyi zorunlu kılıyoruz ($null.Count hatasını önlemek için)
            # Mimari eşleşmesini daha kesin yapmak için başına alt çizgi ekliyoruz (örn: _x64)
            $matchList = @($entries | Where-Object { $_.FileName -match "_$selectedArch" })
            if ($matchList.Count -eq 0) {
                $matchList = @($entries | Where-Object { $_.FileName -match 'neutral' })
            }
            if ($matchList.Count -eq 0) {
                $matchList = @($entries | Where-Object { $_.ArchMatch })
            }
            $archFiltered = if ($matchList.Count -gt 0) { $matchList } else { @($entries) }

                    $latest = $archFiltered | Sort-Object Version -Descending | Select-Object -First 1
                    foreach ($e in ($archFiltered | Sort-Object Version -Descending)) {
                        [void]$allItems.Add([PSCustomObject]@{
                            FileName=$e.FileName; Version=$e.Version; Url=$e.Url; BaseName=$e.BaseName
                            Category=if ($e.Version -eq $latest.Version) { "Latest" } else { "Older" }
                        })
                    }
                }
                foreach ($bn in $depCandidates.Keys) {
                    $entries = $depCandidates[$bn]

            $matchList = @($entries | Where-Object { $_.FileName -match "_$selectedArch" })
            if ($matchList.Count -eq 0) {
                $matchList = @($entries | Where-Object { $_.FileName -match 'neutral' })
            }
            if ($matchList.Count -eq 0) {
                $matchList = @($entries | Where-Object { $_.ArchMatch })
            }
            $archFiltered = if ($matchList.Count -gt 0) { $matchList } else { @($entries) }

                    $latest = $archFiltered | Sort-Object Version -Descending | Select-Object -First 1
                    foreach ($e in ($archFiltered | Sort-Object Version -Descending)) {
                        [void]$allItems.Add([PSCustomObject]@{
                            FileName=$e.FileName; Version=$e.Version; Url=$e.Url; BaseName=$e.BaseName
                            Category=if ($e.Version -eq $latest.Version) { "Dependency" } else { "Older" }
                        })
                    }
                }

                $categoryOrder = @{ "Latest"=0; "Dependency"=1; "Older"=2 }
                $sorted = $allItems | Sort-Object @{E={$categoryOrder[$_.Category]}}, @{E={$_.FileName}}

                # ── Pre-compute download folder (same logic as Download button) ──────
                $fetchDownloadRoot = Join-Path ([Environment]::GetFolderPath("Desktop")) "StoreDownload"
                $fetchFolderName   = $null
                if (-not [string]::IsNullOrEmpty($productIdTextBox.Text)) {
                    if ($productIdTextBox.Text -match '\/([^\/\?]+)(?:\?|$)') { $fetchFolderName = $matches[1] }
                    else { $fetchFolderName = $productIdTextBox.Text -replace '[\\/:*?"<>|]', '_' }
                } elseif (-not [string]::IsNullOrEmpty($packageCombo.Text)) {
                    $fetchFolderName = $packageCombo.Text -replace '[\\/:*?"<>|]', '_'
                }
                if ([string]::IsNullOrWhiteSpace($fetchFolderName)) { $fetchFolderName = $null }
                $fetchPackagePath = if ($fetchFolderName) { Join-Path $fetchDownloadRoot $fetchFolderName } else { $null }
                # ────────────────────────────────────────────────────────────────────

                foreach ($e in $sorted) {
                    $size = Get-RemoteFileSize -url $e.Url
                    $sizeMB = if ($size -gt 0) { "$([math]::Round($size/1MB,2)) MB" } else { "-" }
                    $item = New-Object System.Windows.Forms.ListViewItem($e.FileName)
                    $item.SubItems.Add($e.Version.ToString())
                    $item.SubItems.Add($sizeMB)
                    $item.SubItems.Add("") # Durum sütunu

                    # Check if file already exists in the expected download folder
                    $existingFilePath = if ($fetchPackagePath) { Join-Path $fetchPackagePath $e.FileName } else { $null }
                    $fileAlreadyExists = $existingFilePath -and (Test-Path $existingFilePath)

                    # Always keep Tag as PSCustomObject so Url/StoreRef/SourceUrl are never lost.
                    # Add LocalPath when file already exists on disk so File Info dialog reads manifest.
                    $item.Tag = [PSCustomObject]@{
                        Url       = $e.Url
                        StoreRef  = $e.BaseName
                        SourceUrl = $storeUrl
                        LocalPath = if ($fileAlreadyExists) { $existingFilePath } else { $null }
                    }

                    switch ($e.Category) {
                        "Latest" {
                            $item.Checked = $true
                            $totalLatest++
                            $item.BackColor = [System.Drawing.Color]::FromArgb(235, 255, 235)
                            if ($fileAlreadyExists) {
                                Update-ListViewStatus -Item $item -Status (T 'StatusAlreadyExists') -Type "Success"
                            } else {
                                Update-ListViewStatus -Item $item -Status (T 'StatusReadyToDownload') -Type "Success"
                            }
                        }
                        "Dependency" {
                            $item.Checked = $true
                            $totalDeps++
                            $item.ForeColor = [System.Drawing.Color]::DarkBlue
                            $item.BackColor = [System.Drawing.Color]::FromArgb(235, 245, 255)
                            if ($fileAlreadyExists) {
                                Update-ListViewStatus -Item $item -Status (T 'StatusAlreadyExists') -Type "Info"
                            } else {
                                Update-ListViewStatus -Item $item -Status (T 'StatusReadyToDownload') -Type "Info"
                            }
                        }
                        "Older" {
                            $item.Checked = $false
                            $totalOld++
                            $item.ForeColor = [System.Drawing.Color]::Gray
                            $item.BackColor = [System.Drawing.Color]::FromArgb(248, 248, 248)
                            if ($fileAlreadyExists) {
                                Update-ListViewStatus -Item $item -Status (T 'StatusAlreadyExists') -Type "Default"
                            } else {
                                Update-ListViewStatus -Item $item -Status (T 'StatusReadyToDownload') -Type "Default"
                            }
                        }
                    }
                    $listView.Items.Add($item) | Out-Null
                }

            }
            catch {
                $errItem = New-Object System.Windows.Forms.ListViewItem($rawInput)
                $errItem.SubItems.Add("-")
                $errItem.SubItems.Add("-")
                $errItem.SubItems.Add("")
                $errItem.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 235) # Açık Kırmızı Arka Plan
                Update-ListViewStatus -Item $errItem -Status "Error: $($_.Exception.Message)" -Type "Error"
                $listView.Items.Add($errItem) | Out-Null
                continue
            }
        }

        $progressBar.Value = 100
        $statusLabel.Text = (T 'StatusFetched') -f $totalLatest, $totalDeps, $(if($totalDeps -eq 1){T 'StatusDepWord'}else{T 'StatusDepsWord'}), $totalOld

        # Set lastPackagePath from any fetched file already on disk, then let the
        # shared helper decide the button state based on what is actually CHECKED on disk.
        $anyOnDisk = $listView.Items | Where-Object { $_.Tag -and $_.Tag.LocalPath -and (Test-Path $_.Tag.LocalPath -ErrorAction SilentlyContinue) } | Select-Object -First 1
        if ($anyOnDisk -and $anyOnDisk.Tag.LocalPath) {
            $script:lastPackagePath = [System.IO.Path]::GetDirectoryName($anyOnDisk.Tag.LocalPath)
        }
        Update-InstallAppsButtonState

        Set-UIBusy $false
    }
    catch {
        $statusLabel.Text = (T 'StatusErrorOccurred')
        Set-UIBusy $false
        Show-Toast -Message $_.Exception.Message -Type "Error"
    }
})

$downloadButton.Add_Click({
    try {
        $selectedItems = @($listView.Items | Where-Object { $_.Checked })
        if ($selectedItems.Count -eq 0) {
            Show-Toast -Message (T 'ErrNoSelection') -Type "Warning"
            return
        }
        Set-UIBusy $true -NoSplash

        $selectedArch = if ($archX64.Checked) { "x64" } elseif ($archX86.Checked) { "x86" } elseif ($archArm64.Checked) { "ARM64" } else { "ARM" }
        $selectedRing = if ($ringRetail.Checked) { "Retail" } elseif ($ringRP.Checked) { "RP" } elseif ($ringWIF.Checked) { "WIF" } else { "WIS" }

        # Auto-fetch URLs for items without them - using Runspace to avoid UI freeze
        $needsFetch = @($selectedItems | Where-Object {
            $t = $_.Tag
            -not (($t -is [PSCustomObject] -and $t.Url) -or ($t -is [string] -and $t -match '^https?://'))
        })

        if ($needsFetch.Count -gt 0) {
            $statusLabel.Text = T 'StatusFetching'
            $progressBar.Value = 0
            [System.Windows.Forms.Application]::DoEvents()
            Initialize-WebRequestConfig

            $selectedRingFetch = if ($ringRetail.Checked) { "Retail" } elseif ($ringRP.Checked) { "RP" } elseif ($ringWIF.Checked) { "WIF" } else { "WIS" }
            $selectedArchFetch  = if ($archX64.Checked) { "x64" } elseif ($archX86.Checked) { "x86" } elseif ($archArm64.Checked) { "ARM64" } else { "ARM" }

            # Build lookup dicts: by Identity AND by PackageFamilyName prefix
            $pkgLookup    = @{}  # Identity -> Family
            $pkgByFamily  = @{}  # PFN prefix -> Family
            foreach ($entry in $PackageList) {
                $pkgLookup[$entry.Identity] = $entry.Family.Trim()
                $famVal0 = $entry.Family.Trim()
                # Store by PFN base (before _)
                $pfnBase = ($famVal0 -split '_')[0]
                if ($pfnBase -and -not $pkgByFamily.ContainsKey($pfnBase)) {
                    $pkgByFamily[$pfnBase] = $famVal0
                }
            }

            $fetchResults = [System.Collections.Concurrent.ConcurrentDictionary[string,object]]::new()
            $rsPool = [RunspaceFactory]::CreateRunspacePool(1, 4); $rsPool.Open()
            $rsJobs2 = [System.Collections.ArrayList]::new()
            $fetchIdx = 0

            foreach ($ni in $needsFetch) {
                $fetchIdx++
                $itemKey = "$fetchIdx"  # unique key per item
                $pkgName = $ni.Text     # full app name as shown (e.g. "Microsoft.ScreenSketch")
                # Look up by exact Identity match first, then prefix match
                $famVal = $null
                # 1. Exact Identity match
                if ($pkgLookup.ContainsKey($pkgName)) {
                    $famVal = $pkgLookup[$pkgName]
                }
                # 2. Check item.Tag for PackageFamilyName (from Check Installed Apps result items)
                if (-not $famVal) {
                    $tagObj0 = $ni.Tag
                    $pfnFromTag = $null
                    if ($tagObj0 -is [PSCustomObject] -and $tagObj0.PSObject.Properties['PackageFamilyName']) {
                        $pfnFromTag = $tagObj0.PackageFamilyName
                    }
                    if ($pfnFromTag -and $pfnFromTag -ne '-') {
                        $pfnBase0 = ($pfnFromTag -split '_')[0]
                        if ($pkgByFamily.ContainsKey($pfnBase0)) {
                            $famVal = $pkgByFamily[$pfnBase0]
                        } else {
                            $famVal = $pfnFromTag  # use PFN directly
                        }
                    }
                }
                # 3. Check SubItems for any PackageFamilyName-like value
                if (-not $famVal) {
                    foreach ($si in $ni.SubItems) {
                        $siText = $si.Text
                        if ($siText -match '^[A-Za-z0-9]+\.[A-Za-z0-9].*_[a-z0-9]{13}$') {
                            $pfnBase0 = ($siText -split '_')[0]
                            if ($pkgByFamily.ContainsKey($pfnBase0)) {
                                $famVal = $pkgByFamily[$pfnBase0]
                            } else {
                                $famVal = $siText
                            }
                            break
                        }
                    }
                }
                # 3. Identity prefix/suffix match
                if (-not $famVal) {
                    foreach ($k in $pkgLookup.Keys) {
                        if ($pkgName -like "$k*" -or $k -like "$pkgName*") { $famVal = $pkgLookup[$k]; break }
                    }
                }
                # 4. Fallback: use app name as PackageFamilyName
                if (-not $famVal) { $famVal = $pkgName }
                $ps2 = [PowerShell]::Create(); $ps2.RunspacePool = $rsPool
                [void]$ps2.AddScript({
                    param($itemKey, $pkgName, $famVal, $ring, $arch, $resultDict)
                    function Do-Fetch2 { param($p,$r,$type)
                        try {
                            $encoded = [Uri]::EscapeDataString($p)
                            $body = "type=$type&url=$encoded&ring=$r&lang=en-US"
                            $bb = [System.Text.Encoding]::UTF8.GetBytes($body)
                            $req = [System.Net.HttpWebRequest]::Create("https://store.rg-adguard.net/api/GetFiles")
                            $req.Method="POST"; $req.ContentType="application/x-www-form-urlencoded"
                            $req.ContentLength=$bb.Length
                            $req.UserAgent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
                            $req.Referer="https://store.rg-adguard.net/"; $req.Timeout=25000
                            [System.Net.ServicePointManager]::SecurityProtocol=[System.Net.SecurityProtocolType]::Tls12
                            $rs3=$req.GetRequestStream(); $rs3.Write($bb,0,$bb.Length); $rs3.Close()
                            $resp=$req.GetResponse()
                            $rdr=New-Object System.IO.StreamReader($resp.GetResponseStream(),[System.Text.Encoding]::UTF8)
                            $h=$rdr.ReadToEnd(); $rdr.Close(); $resp.Close(); return $h
                        } catch { return "" }
                    }
                    function Get-MainPkg { param($html,$arch)
                        $links=[regex]::Matches($html,'<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
                        $bestUrl=$null; $bestFn=$null; $bestV=[Version]"0.0.0.0"; $isBndl=$false
                        # Also store all links for dep resolution later
                        $allLinks = @()
                        foreach ($lk in $links) {
                            $fn=$lk.Groups[2].Value; $url2=$lk.Groups[1].Value
                            if ($fn -match 'BlockMap|\.eappx|\.emsix') { continue }
                            if ($fn -notmatch '\.(appx|appxbundle|msix|msixbundle)$') { continue }
                            $allLinks += [PSCustomObject]@{ Fn=$fn; Url=$url2 }
                        }
                        foreach ($pass in 1,2) {
                            foreach ($lk in $allLinks) {
                                $fn=$lk.Fn; $url2=$lk.Url
                                $pb=($fn -split '_')[0]
                                if ($pb -match 'VCLibs|NET\.Native|WinJS|UI\.Xaml|WinAppRuntime|WindowsAppRuntime') { continue }
                                if ($pass -eq 1 -and $fn -notmatch $arch -and $fn -notmatch '_neutral_') { continue }
                                $pp=$fn -split '_'; if ($pp.Count -lt 2) { continue }
                                try {
                                    $v=[Version]$pp[1]; $ib=$fn -match '\.(appxbundle|msixbundle)$'
                                    if (($ib -and -not $isBndl) -or ($ib -eq $isBndl -and $v -gt $bestV)) {
                                        $bestV=$v; $bestUrl=$url2; $bestFn=$fn; $isBndl=$ib
                                    }
                                } catch {}
                            }
                            if ($bestUrl) { break }
                        }
                        return [PSCustomObject]@{
                            Main     = [PSCustomObject]@{ Url=$bestUrl; FileName=$bestFn; Version=$bestV }
                            AllLinks = $allLinks
                        }
                    }
                    $ftype = if ($famVal -match '^https?://') { "url" } else { "PackageFamilyName" }
                    $html2 = Do-Fetch2 -p $famVal -r $ring -type $ftype
                    $result2 = Get-MainPkg -html $html2 -arch $arch
                    if (-not $result2.Main.Url -and $ring -ne "Retail") {
                        $html2 = Do-Fetch2 -p $famVal -r "Retail" -type $ftype
                        $result2 = Get-MainPkg -html $html2 -arch $arch
                    }
                    # Also get file size via HEAD request
                    $fileSize = -1
                    if ($result2.Main.Url) {
                        try {
                            $req3 = [System.Net.HttpWebRequest]::Create($result2.Main.Url)
                            $req3.Method = "HEAD"
                            $req3.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
                            $req3.Timeout = 10000
                            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
                            $resp3 = $req3.GetResponse()
                            $fileSize = $resp3.ContentLength
                            $resp3.Close()
                        } catch { $fileSize = -1 }
                    }
                    $result2 | Add-Member -NotePropertyName FileSize -NotePropertyValue $fileSize -Force
                    $resultDict.TryAdd($itemKey, $result2) | Out-Null
                })
                [void]$ps2.AddParameters(@{ itemKey=$itemKey; pkgName=$pkgName; famVal=$famVal; ring=$selectedRingFetch; arch=$selectedArchFetch; resultDict=$fetchResults })
                $h2 = $ps2.BeginInvoke()
                [void]$rsJobs2.Add([PSCustomObject]@{ PS=$ps2; Handle=$h2; ItemKey=$itemKey; PkgName=$pkgName; Item=$ni })
            }

            # Poll until all done, assign results immediately when job completes
            $fetchDone2 = 0
            while ($rsJobs2.Count -gt 0) {
                $completed2 = @($rsJobs2 | Where-Object { $_.Handle.IsCompleted })
                foreach ($job2 in $completed2) {
                    try { $job2.PS.EndInvoke($job2.Handle) } catch {}
                    try { $job2.PS.Dispose() } catch {}
                    # Assign result directly to the item this job was for
                    $ik  = $job2.ItemKey
                    $ni2 = $job2.Item
                    $pn2 = $job2.PkgName
                    if ($fetchResults.ContainsKey($ik) -and $fetchResults[$ik].Main.Url) {
                        $fr = $fetchResults[$ik]
                        $ni2.Tag  = [PSCustomObject]@{
                            Url      = $fr.Main.Url
                            StoreRef = $pn2
                            AllLinks = $fr.AllLinks
                        }
                        $ni2.Text = $fr.Main.FileName
                        $ni2.SubItems[1].Text = $fr.Main.Version.ToString()
                        $sizeTxt = if ($fr.FileSize -gt 0) { "$([Math]::Round($fr.FileSize/1MB,2)) MB" } else { "-" }
                        $ni2.SubItems[2].Text = $sizeTxt
                        $ni2.SubItems[3].Text = T 'StatusReadyToDownload'
                    } else {
                        $ni2.SubItems[3].Text = T 'StatusNotFound'
                        $ni2.Checked = $false
                    }
                    [void]$rsJobs2.Remove($job2)
                    $fetchDone2++
                    $statusLabel.Text = (T 'StatusFetching')
                    $progressBar.Value = [Math]::Round(($fetchDone2 / $needsFetch.Count) * 40)
                    [System.Windows.Forms.Application]::DoEvents()
                }
                if ($rsJobs2.Count -gt 0) { Start-Sleep -Milliseconds 150; [System.Windows.Forms.Application]::DoEvents() }
            }
            $rsPool.Close(); $rsPool.Dispose()
            $selectedItems = @($listView.Items | Where-Object { $_.Checked })
        }
        $downloadPath = Join-Path ([Environment]::GetFolderPath("Desktop")) "StoreDownload"
        if (-not (Test-Path $downloadPath)) { New-Item -ItemType Directory -Path $downloadPath | Out-Null }

        # Determine folder name from active source
        $folderName = $null
        if (-not [string]::IsNullOrEmpty($productIdTextBox.Text)) {
            if ($productIdTextBox.Text -match '\/([^\/\?]+)(?:\?|$)') { $folderName = $matches[1] }
            else { $folderName = $productIdTextBox.Text -replace '[\\/:*?"<>|]', '_' }
        } elseif (-not [string]::IsNullOrEmpty($packageCombo.Text)) {
            $folderName = $packageCombo.Text -replace '[\\/:*?"<>|]', '_'
        } else {
            # Use app name from first selected item
            $firstItem = $selectedItems | Select-Object -First 1
            if ($firstItem) {
                $rawName = $firstItem.Text -split '_' | Select-Object -First 1
                $folderName = $rawName -replace '[\\/:*?"<>|]', '_'
            }
        }
        if ([string]::IsNullOrWhiteSpace($folderName)) {
            $folderName = "StorePackages_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
        }

        $packagePath = Join-Path $downloadPath $folderName
        if (-not (Test-Path $packagePath)) { New-Item -ItemType Directory -Path $packagePath | Out-Null }

        $total   = $selectedItems.Count
        $current = 0

        foreach ($item in $selectedItems) {
            $current++
            $fileName = $item.Text
            $filePath = Join-Path $packagePath $fileName

            if (Test-Path $filePath) {
                $item.SubItems[3].Text = "Already exists - skipping"
                continue
            }

            # Get URL from item Tag or fallback to lastResponse lookup
            $tagObj = $item.Tag
            $url = if ($tagObj -is [PSCustomObject] -and $tagObj.Url) { $tagObj.Url }
                   elseif ($tagObj -is [string] -and $tagObj) { $tagObj }
                   else { $null }
            if (-not $url) {
                if ($script:lastResponse) {
                    $matchingLink = $script:lastResponse | Where-Object { $_.Groups[2].Value -eq $fileName } | Select-Object -First 1
                    if ($matchingLink) {
                        $urlCandidate = $matchingLink.Groups[1].Value
                        if (-not [string]::IsNullOrWhiteSpace($urlCandidate)) { $url = $urlCandidate }
                    }
                }
                if (-not $url) { $item.SubItems[3].Text = "No download URL - use Fetch first"; continue }
            }
            try {
                $req = [System.Net.HttpWebRequest]::Create($url)
                $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
                $resp        = $req.GetResponse()
                $totalBytes  = $resp.ContentLength
                $respStream  = $resp.GetResponseStream()
                $fileStream  = [System.IO.File]::Create($filePath)
                $buffer      = New-Object byte[] 65536
                $downloadedBytes = 0

                while (($read = $respStream.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    $fileStream.Write($buffer, 0, $read)
                    $downloadedBytes += $read
                    $dl  = [Math]::Round($downloadedBytes / 1MB, 2)
                    $tot = [Math]::Round($totalBytes / 1MB, 2)
                    $pct = if ($totalBytes -gt 0) { [Math]::Round(($downloadedBytes / $totalBytes) * 100) } else { 0 }
                    $progressBar.Value = $pct
                    $item.SubItems[3].Text = "$dl MB / $tot MB ($pct%) [$current/$total]"
                    $statusLabel.Text = (T 'StatusDownloading') -f $fileName
                    [System.Windows.Forms.Application]::DoEvents()
                    if ($script:cancelDownload) {
                        $fileStream.Close(); $respStream.Close(); $resp.Close()
                        Remove-Item $filePath -Force -ErrorAction SilentlyContinue
                        $item.SubItems[3].Text = "Cancelled"
                        throw "Download cancelled by user"
                    }
                }

                $fileStream.Close()
                $respStream.Close()
                $resp.Close()

                $sizeMB = [Math]::Round($totalBytes / 1MB, 2)
                $item.SubItems[3].Text = "Downloaded ($sizeMB MB)"
                $prevTag = $item.Tag
                $item.Tag = $filePath

                # If this is a bundle, read manifest to resolve exact deps
                if ($fileName -match '\.(appxbundle|msixbundle)$') {
                    try {
                        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
                        $zip = [System.IO.Compression.ZipFile]::OpenRead($filePath)
                        $manifestEntry = $zip.Entries | Where-Object { $_.Name -eq 'AppxBundleManifest.xml' } | Select-Object -First 1
                        if ($manifestEntry) {
                            $reader = New-Object System.IO.StreamReader($manifestEntry.Open())
                            $manifestXml = [xml]$reader.ReadToEnd()
                            $reader.Close()

                            $reqDeps = $manifestXml.SelectNodes("//*[local-name()='PackageDependency']")
                            if ($reqDeps -and $reqDeps.Count -gt 0) {
                                $allLinks = if ($prevTag -is [PSCustomObject] -and $prevTag.AllLinks) { $prevTag.AllLinks } else { @() }
                                $selectedArch2 = if ($archX64.Checked) { "x64" } elseif ($archX86.Checked) { "x86" } elseif ($archArm64.Checked) { "ARM64" } else { "ARM" }
                                $downloadedDeps = @{}

                                # First pass: resolve all deps and add to listView
                                $depQueue = [System.Collections.ArrayList]::new()
                                foreach ($dep in $reqDeps) {
                                    $depName = $dep.Name
                                    if ([string]::IsNullOrEmpty($depName) -or $downloadedDeps.ContainsKey($depName)) { continue }
                                    $depMinVer = try { [Version]$dep.MinVersion } catch { [Version]"0.0.0.0" }
                                    $bestDepUrl = $null; $bestDepFn = $null; $bestDepVer = [Version]"0.0.0.0"
                                    # Arch-scored matching: exact arch > neutral > x64 fallback
                                    $archScores = @{}
                                    foreach ($lk in $allLinks) {
                                        $fn3 = $lk.Fn; $url3 = $lk.Url
                                        $pb3 = ($fn3 -split '_')[0]
                                        if ($pb3 -notmatch [regex]::Escape($depName)) { continue }
                                        $pp3 = $fn3 -split '_'; if ($pp3.Count -lt 2) { continue }
                                        $score = 0
                                        if ($fn3 -match $selectedArch2) { $score = 3 }
                                        elseif ($fn3 -match '_neutral_') { $score = 2 }
                                        elseif ($fn3 -match '_x64_' -and $selectedArch2 -eq 'x64') { $score = 1 }
                                        else { continue }
                                        try {
                                            $v3 = [Version]$pp3[1]
                                            if ($v3 -ge $depMinVer) {
                                                $key = "$depName|$score"
                                                if (-not $archScores.ContainsKey($key) -or $v3 -gt $archScores[$key].Version) {
                                                    $archScores[$key] = [PSCustomObject]@{ Url=$url3; FileName=$fn3; Version=$v3; Score=$score }
                                                }
                                            }
                                        } catch {}
                                    }
                                    # Pick highest scored match
                                    $best = $archScores.Values | Sort-Object Score -Descending | Select-Object -First 1
                                    if ($best) {
                                        $downloadedDeps[$depName] = $true
                                        $depFilePath = Join-Path $packagePath $best.FileName
                                        if (-not (Test-Path $depFilePath)) {
                                            $depLvi = New-Object System.Windows.Forms.ListViewItem($best.FileName)
                                            $depLvi.SubItems.Add($best.Version.ToString())
                                            $depLvi.SubItems.Add("Queued")
                                            $depLvi.SubItems.Add("Waiting to download...")
                                            $depLvi.ForeColor = [System.Drawing.Color]::DarkBlue
                                            $depLvi.BackColor = [System.Drawing.Color]::FromArgb(235,245,255)
                                            $listView.Items.Add($depLvi) | Out-Null
                                            [void]$depQueue.Add([PSCustomObject]@{ Lvi=$depLvi; Url=$best.Url; Dest=$depFilePath })
                                        }
                                    }
                                }
                                [System.Windows.Forms.Application]::DoEvents()

                                # Second pass: download all queued deps
                                foreach ($dq in $depQueue) {
                                    $dq.Lvi.SubItems[2].Text = "-"
                                    $dq.Lvi.SubItems[3].Text = "Downloading..."
                                    [System.Windows.Forms.Application]::DoEvents()
                                    Download-StoreFile -Url $dq.Url -Dest $dq.Dest -Lvi $dq.Lvi
                                }
                            }
                        }
                        $zip.Dispose()
                    } catch { <# manifest read failed #> }
                }
            }
            catch {
                if ($fileStream) { $fileStream.Close() }
                $item.SubItems[3].Text = "Download failed: $($_.Exception.Message)"
            }
        }

        # Show download summary and open folder
        $downloadedFiles = Get-ChildItem -Path $packagePath -Include *.appx,*.appxbundle,*.msix,*.msixbundle -Recurse -ErrorAction SilentlyContinue
        $fileCount = if ($downloadedFiles) { $downloadedFiles.Count } else { 0 }
        if ($fileCount -gt 0) {
            $script:lastPackagePath = $packagePath
            # After download, refresh each listview item Tag.LocalPath for newly-present files
            foreach ($lvi in $listView.Items) {
                $candidate = Join-Path $packagePath $lvi.Text
                if (Test-Path $candidate) {
                    if ($lvi.Tag -is [PSCustomObject]) {
                        $lvi.Tag | Add-Member -MemberType NoteProperty -Name LocalPath -Value $candidate -Force
                    }
                }
            }
            Update-InstallAppsButtonState
            $statusLabel.Text = (T 'StatusDone') -f $fileCount, $packagePath
            $progressBar.Value = 100
        } else {
            $statusLabel.Text = T 'StatusNoFiles'
            $progressBar.Value = 0
        }
        Set-UIBusy $false
    }
    catch {
        $errMsg2 = $_.Exception.Message
        Set-UIBusy $false
        if ($errMsg2 -ne "Download cancelled by user") {
            Show-Toast -Message $errMsg2 -Type "Error"
        } else {
            $statusLabel.Text = T 'StatusDownloadCancelled'
        }
    }
})

$installButton.Add_Click({
    $dlFolder = Join-Path ([Environment]::GetFolderPath("Desktop")) "StoreDownload"
    if (Test-Path $dlFolder) {
        Start-Process explorer.exe -ArgumentList $dlFolder
    } else {
        Show-Toast -Message (T 'ErrNoFolder') -Type "Info"
    }
})

# Handler for Install Apps button – installs downloaded packages with auto-dependency resolution
$installAppsButton.Add_Click({
    try {
        # ═══════════════════════════════════════════════════════════════
        # STRICT SELECTION: only install what's CHECKED in the listView.
        # Dependencies (unchecked blue rows) come along automatically.
        # ═══════════════════════════════════════════════════════════════
        $checkedItems = @($listView.Items | Where-Object { $_.Checked })
        if ($checkedItems.Count -eq 0) {
            Show-Toast -Message (T 'ErrNoSelection') -Type "Warning"
            return
        }

        # Resolve each CHECKED item to a physical file on disk.
        # Order of precedence: Tag.DroppedFile → lastPackagePath\fileName → droppedPackageFolder\fileName
        $selectedFiles  = [System.Collections.ArrayList]@()
        $notDownloaded  = [System.Collections.ArrayList]@()

        foreach ($itm in $checkedItems) {
            $fn = $itm.Text
            $found = $null
            # a) Drag-dropped packages carry the full path in Tag.DroppedFile
            if ($itm.Tag -and $itm.Tag.DroppedFile -and (Test-Path $itm.Tag.DroppedFile)) {
                $found = $itm.Tag.DroppedFile
            }
            # b) Fetched+downloaded packages live under $script:lastPackagePath
            elseif ($script:lastPackagePath -and (Test-Path (Join-Path $script:lastPackagePath $fn))) {
                $found = Join-Path $script:lastPackagePath $fn
            }
            # c) Mixed case: drag-drop staging folder
            elseif ($script:droppedPackageFolder -and (Test-Path (Join-Path $script:droppedPackageFolder $fn))) {
                $found = Join-Path $script:droppedPackageFolder $fn
            }
            if ($found) {
                [void]$selectedFiles.Add($found)
            } else {
                [void]$notDownloaded.Add($fn)
            }
        }

        if ($selectedFiles.Count -eq 0) {
            $msg = (T 'StatusInstallNoPkg')
            if ($notDownloaded.Count -gt 0) {
                $msg += "`n`nChecked items not yet downloaded:`n - " + ($notDownloaded -join "`n - ")
            }
            Show-Toast -Message $msg -Type "Info"
            return
        }

        # Stage the checked files into a fresh temp folder so the existing
        # Invoke-Installation function (which scans a folder) only sees these.
        # Also pull in any sibling dependency files already on disk so appx auto-resolves them.
        $stagingRoot = Join-Path $env:TEMP ("MSAM_Install_" + (Get-Date -Format 'yyyyMMdd_HHmmss'))
        New-Item -ItemType Directory -Path $stagingRoot -Force | Out-Null

        # Copy selected main files
        foreach ($f in $selectedFiles) {
            $dest = Join-Path $stagingRoot ([System.IO.Path]::GetFileName($f))
            if (-not (Test-Path $dest)) { Copy-Item $f $dest -Force -ErrorAction SilentlyContinue }
        }

        # Pull in dependency files ONLY if a main app (bundle or non-framework single) is being installed.
        # When the user selected only framework/dep packages, skip this so unselected files are not pulled in.
        $depPattern = 'VCLibs|UI\.Xaml|NET\.Native|WinJS|WindowsAppRuntime'
        $stagingHasMainApp = (Get-ChildItem -Path $stagingRoot -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -notmatch $depPattern -and $_.Extension -match '\.(appx|msix|appxbundle|msixbundle)$' }).Count -gt 0

        if ($stagingHasMainApp) {
            $sourceDirs = @()
            if ($script:lastPackagePath)       { $sourceDirs += $script:lastPackagePath }
            if ($script:droppedPackageFolder)  { $sourceDirs += $script:droppedPackageFolder }
            $sourceDirs = $sourceDirs | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique

            foreach ($sd in $sourceDirs) {
                $depFiles = Get-ChildItem -Path $sd -File -ErrorAction SilentlyContinue |
                            Where-Object { $_.Name -match $depPattern -and $_.Extension -match '\.(appx|msix|appxbundle|msixbundle)$' }
                foreach ($df in $depFiles) {
                    $dest = Join-Path $stagingRoot $df.Name
                    if (-not (Test-Path $dest)) { Copy-Item $df.FullName $dest -Force -ErrorAction SilentlyContinue }
                }
            }
        }

        # Final verification
        $pkgFiles = Get-ChildItem -Path $stagingRoot -Include *.appx,*.appxbundle,*.msix,*.msixbundle -Recurse -ErrorAction SilentlyContinue
        if ($pkgFiles.Count -eq 0) {
            Show-Toast -Message (T 'StatusInstallNoPkg') -Type "Info"
            Remove-Item $stagingRoot -Recurse -Force -ErrorAction SilentlyContinue
            return
        }

        # Install from the staging folder — only the selected files + their dependencies
        Invoke-Installation -packagePath $stagingRoot -showSuccessMessage $true -allUsers $true

        # Clean up staging folder
        Remove-Item $stagingRoot -Recurse -Force -ErrorAction SilentlyContinue

        # Clean up drag-drop staging folder after install (matches previous behaviour)
        if ($script:droppedPackageFolder -and (Test-Path $script:droppedPackageFolder)) {
            Remove-Item $script:droppedPackageFolder -Recurse -Force -ErrorAction SilentlyContinue
            $script:droppedPackageFolder = $null
        }
    }
    catch {
        Show-Toast -Message $_.Exception.Message -Type "Error"
    }
})

# Handler for updating installed apps
$installedAppsButton.Add_Click({
    try {
        # Spinner frames for loading animation
        $script:spinnerFrames = @('⠋', '⠙', '⠹', '⠸', '⠼', '⠴', '⠦', '⠧', '⠇', '⠏')
        $script:spinnerIdx = 0

        # Stop any running version fetch timer from previous session
        if ($script:pollTimer) { try { $script:pollTimer.Stop() } catch {} }
        $statusLabel.Text = T 'StatusScanning'
        $progressBar.Value = 0
        [System.Windows.Forms.Application]::DoEvents()

        $systemPkgPatterns = 'LanguageExperiencePack|LanguageFeatures|WinAppRuntime|WindowsAppRuntime|MicrosoftCorporationII\.WinAppRuntime|Microsoft\.SecHealthUI|Microsoft\.SecHealth|Windows\.CBSPreview|NcsiUwpApp|DesktopAppInstaller|Microsoft\.DesktopAppInstaller|Microsoft\.Copilot|Microsoft\.549981C3F5F10|Microsoft\.Windows\.Cortana|Microsoft\.Winget\.|Microsoft\.UI\.Xaml|Microsoft\.VCLibs|Microsoft\.NET\.Native|Microsoft\.DirectXRuntime|Microsoft\.Services\.Store|Microsoft\.AsyncTextService|Microsoft\.BioEnrollment|Microsoft\.CredDialogHost|Microsoft\.ECApp|Microsoft\.LockApp|Microsoft\.MicrosoftEdge\.Stable|Microsoft\.Windows\.Apprep|Microsoft\.Windows\.AssignedAccessLockApp|Microsoft\.Windows\.CallingShellApp|Microsoft\.Windows\.CapturePicker|Microsoft\.Windows\.CloudExperienceHost|Microsoft\.Windows\.ContentDeliveryManager|Microsoft\.Windows\.Holographic|Microsoft\.Windows\.NarratorQuickStart|Microsoft\.Windows\.OOBENetworkCaptivePortal|Microsoft\.Windows\.OOBENetworkConnectionFlow|Microsoft\.Windows\.ParentalControls|Microsoft\.Windows\.PeopleExperienceHost|Microsoft\.Windows\.PinningConfirmationDialog|Microsoft\.Windows\.PrintQueueActionCenter|Microsoft\.Windows\.SecHealthUI|Microsoft\.Windows\.ShellExperienceHost|Microsoft\.Windows\.StartMenuExperienceHost|Microsoft\.Windows\.XGpuEjectDialog|Microsoft\.XboxGameCallableUI|Windows\.CBSPreview|Windows\.PrintDialog'

        $seen = @{}
        $mergedApps = [System.Collections.ArrayList]@()

        $provisionedApps = Get-AppxProvisionedPackage -Online | Where-Object {
            -not [string]::IsNullOrWhiteSpace($_.PackageFamilyName) -and
            $_.DisplayName -notmatch '^Microsoft\.(NET|VCLibs|UI\.Xaml|WinJS)' -and
            $_.PackageFamilyName -notmatch $systemPkgPatterns -and
            $_.DisplayName     -notmatch $systemPkgPatterns
        }
        $allUserApps = Get-AppxPackage -AllUsers | Where-Object {
            $_.IsFramework -eq $false -and $_.SignatureKind -eq "Store" -and
            -not [string]::IsNullOrWhiteSpace($_.PackageFamilyName) -and
            $_.PackageFamilyName -notmatch $systemPkgPatterns -and
            $_.Name             -notmatch $systemPkgPatterns
        }

        foreach ($p in $provisionedApps) {
            $key = $p.PackageFamilyName
            if (-not $seen.ContainsKey($key)) {
                $seen[$key] = $true
                [void]$mergedApps.Add([PSCustomObject]@{
                    Name=$( if ($p.DisplayName) { $p.DisplayName } else { $key } )
                    Version=$( if ($p.Version) { $p.Version } else { "0.0.0.0" } )
                    PackageFamilyName=$key; Architecture="AllUsers"; Source="Provisioned"
                })
            }
        }
        foreach ($a in $allUserApps) {
            $key = $a.PackageFamilyName
            if (-not $seen.ContainsKey($key)) {
                $seen[$key] = $true
                [void]$mergedApps.Add([PSCustomObject]@{
                    Name=$( if ($a.Name) { $a.Name } else { $key } )
                    Version=$( if ($a.Version) { $a.Version } else { "0.0.0.0" } )
                    PackageFamilyName=$key
                    Architecture=$( if ($a.Architecture) { $a.Architecture } else { "Unknown" } )
                    Source="PerUser"
                })
            }
        }
        $mergedApps = $mergedApps | Sort-Object Name

        if ($mergedApps.Count -eq 0) {
            Show-Toast -Message (T 'ErrNoPackage') -Type "Info"
            $statusLabel.Text = T 'StatusReady'; return
        }

        $updateForm = New-Object System.Windows.Forms.Form
        $updateForm.Text = T 'DlgCheckTitle'
        $updateForm.StartPosition    = "Manual"
        $updateForm.Size             = $form.Size
        $updateForm.Location         = $form.Location
        $updateForm.FormBorderStyle  = "Sizable"
        $updateForm.MinimumSize      = $form.MinimumSize
        $updateForm.ShowInTaskbar    = $false
        $updateForm.Icon             = $form.Icon
        $updateForm.Font             = New-Object System.Drawing.Font("Segoe UI", 9)
        $updateForm.BackColor        = [System.Drawing.SystemColors]::Control

        $contentPanel = New-Object System.Windows.Forms.Panel
        $contentPanel.Dock = "Fill"
        $updateForm.Controls.Add($contentPanel)

        # Info bar
        $currentRingName = if ($ringRetail.Checked) { "Retail" } elseif ($ringRP.Checked) { "Preview" } elseif ($ringWIF.Checked) { "Fast" } else { "Slow" }

        $lblCount = New-Object System.Windows.Forms.Label
        $lblCount.Text = (T 'DlgAppsFound') -f $mergedApps.Count
        $script:updateLblCount = $lblCount
         $lblCount.Location = New-Object System.Drawing.Point(10, 11)
         $lblCount.Size = New-Object System.Drawing.Size(295, 18)
        $contentPanel.Controls.Add($lblCount)

        # Ring selector
        $lblRing = New-Object System.Windows.Forms.Label
        $lblRing.Text = T 'DlgRingLabel'
         $lblRing.Location = New-Object System.Drawing.Point(312, 11)
         $lblRing.AutoSize = $true
        $contentPanel.Controls.Add($lblRing)

        $ringCombo = New-Object System.Windows.Forms.ComboBox
         $ringCombo.Location = New-Object System.Drawing.Point(356, 8)
         $ringCombo.Size = New-Object System.Drawing.Size(110, 22)
        $ringCombo.DropDownStyle = "DropDownList"
        @("Retail","Preview","Fast","Slow") | ForEach-Object { $ringCombo.Items.Add($_) | Out-Null }
        $ringCombo.SelectedItem = $currentRingName
        $contentPanel.Controls.Add($ringCombo)

         # Refresh/Yenile button next to ring combo
         $btnRefresh = New-Object System.Windows.Forms.Button
         $btnRefresh.Text = if ($script:Lang -eq 'TR') { 'Yenile' } else { 'Refresh' }
         $btnRefresh.Size = New-Object System.Drawing.Size(50, 22)
         $btnRefresh.Location = New-Object System.Drawing.Point(472, 8)
         $btnRefresh.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
         $btnRefresh.FlatAppearance.BorderSize = 1
         $btnRefresh.Cursor = [System.Windows.Forms.Cursors]::Hand
         $contentPanel.Controls.Add($btnRefresh)

        # Search
        $searchBox = New-Object System.Windows.Forms.TextBox
         $searchBox.Location = New-Object System.Drawing.Point(10, 34)
         $searchBox.Size = New-Object System.Drawing.Size(165, 22)
        $searchBox.ForeColor = [System.Drawing.Color]::Gray
        $searchBox.Text = T 'DlgSearch'
        $contentPanel.Controls.Add($searchBox)

        # Select All
        $chkAll = New-Object System.Windows.Forms.CheckBox
        $chkAll.Text = T 'DlgSelectAll'
        $chkAll.Cursor = [System.Windows.Forms.Cursors]::Hand
        $chkAll.Checked = $true
         $chkAll.Location = New-Object System.Drawing.Point(188, 36)
         $chkAll.Size = New-Object System.Drawing.Size(100, 20)
        $contentPanel.Controls.Add($chkAll)

        # Install mode
        $lblInstMode = New-Object System.Windows.Forms.Label
        $lblInstMode.Text = T 'DlgInstallMode'
        $lblInstMode.AutoSize = $true
        $lblInstMode.Location = New-Object System.Drawing.Point(10, 60)
        $contentPanel.Controls.Add($lblInstMode)
        $radAllUsers = New-Object System.Windows.Forms.RadioButton
        $radAllUsers.Text = T 'DlgInstallAllUsers'
        $radAllUsers.Checked = $true; $radAllUsers.AutoSize = $true
        $radAllUsers.Location = New-Object System.Drawing.Point(68, 58)
        $radAllUsers.Cursor = [System.Windows.Forms.Cursors]::Hand
        $contentPanel.Controls.Add($radAllUsers)
        $radCurrentUser = New-Object System.Windows.Forms.RadioButton
        $radCurrentUser.Text = T 'DlgInstallCurrentUser'
        $radCurrentUser.AutoSize = $true
        $radCurrentUser.Location = New-Object System.Drawing.Point(196, 58)
        $radCurrentUser.Cursor = [System.Windows.Forms.Cursors]::Hand
        $contentPanel.Controls.Add($radCurrentUser)

        # Status label for version fetch progress
        $lblFetchStatus = New-Object System.Windows.Forms.Label
        $lblFetchStatus.Text = T 'DlgStoreLoading'
         $lblFetchStatus.Location = New-Object System.Drawing.Point(295, 37)
         $lblFetchStatus.Size = New-Object System.Drawing.Size(455, 18)
        $lblFetchStatus.ForeColor = [System.Drawing.Color]::Gray
        $contentPanel.Controls.Add($lblFetchStatus)

        # Bottom panel (docked) - so buttons are always correctly placed
        $bottomPanel = New-Object System.Windows.Forms.Panel
        $bottomPanel.Dock = "Bottom"
        $bottomPanel.Height = 55
        $bottomPanel.BackColor = [System.Drawing.Color]::FromArgb(240, 240, 240)
        $updateForm.Controls.Add($bottomPanel) # Form'a doğrudan ekle (contentPanel üzerinde kalmasın)

        # Progress bar inside bottom panel
        $updateProgress = New-Object System.Windows.Forms.ProgressBar
        $updateProgress.Style = "Continuous"
        $bottomPanel.Controls.Add($updateProgress)

        $btnCancel = New-Object System.Windows.Forms.Button
        $btnCancel.Text = T 'DlgCancel'
        $btnCancel.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnCancel.DialogResult = "Cancel"
        $bottomPanel.Controls.Add($btnCancel)

        $btnUpdate = New-Object System.Windows.Forms.Button
        $btnUpdate.Text = T 'DlgUpdateSelected'
        $btnUpdate.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnUpdate.DialogResult = "OK"
        $btnUpdate.Enabled = $false
        $bottomPanel.Controls.Add($btnUpdate)

        # ListView
        $appList = New-Object System.Windows.Forms.ListView
        $appList.View = [System.Windows.Forms.View]::Details
        $appList.FullRowSelect = $true
        $appList.GridLines = $true
        $appList.CheckBoxes = $true
        $appList.BackColor = [System.Drawing.SystemColors]::Window
        $appList.Font = New-Object System.Drawing.Font("Segoe UI", 9)
        $appList.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor
                           [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
        # Initial size/location is set by UpdateDialogLayout on Load; no hardcoded values needed
        $appList.Columns.Add((T 'DlgColApp'),    170) | Out-Null
        $appList.Columns.Add((T 'DlgColInstVer'),  100) | Out-Null
        $appList.Columns.Add((T 'DlgColStoreVer'),      100) | Out-Null
        $appList.Columns.Add((T 'DlgColFamily'), -2)  | Out-Null
        $appList.Columns.Add((T 'DlgColArch'),            55) | Out-Null
        # ── Dynamic layout: called on Load and Resize ───────────────────
        $script:UpdateDialogLayout = {
            $pad = 12
            $gap = 10
            $fw  = [int]$updateForm.ClientSize.Width
            $fh  = [int]$updateForm.ClientSize.Height
            $fpw = [int]$bottomPanel.ClientSize.Width

            # Row 1: Info & Ring
            $btnRefW = 70; $rComboW = 100; $rLblW = 45
            $rx = $fw - $pad - $btnRefW
            $btnRefresh.SetBounds($rx, 8, $btnRefW, 24)
            $rx -= ($rComboW + $gap)
            $ringCombo.SetBounds($rx, 8, $rComboW, 24)
            $rx -= ($rLblW + 2)
            $lblRing.SetBounds($rx, 11, $rLblW, 18)
            $lblCount.SetBounds($pad, 11, ($rx - $pad - 5), 18)

            # Row 2: Search & ChkAll
            $sBoxW = 160; $cAllW = 100
            $searchBox.SetBounds($pad, 40, $sBoxW, 22)
            $chkAll.SetBounds(($pad + $sBoxW + $gap), 42, $cAllW, 20)
            $stX = $pad + $sBoxW + $gap + $cAllW + $gap
            $lblFetchStatus.SetBounds($stX, 43, ($fw - $stX - $pad), 18)

            # Row 3: Install Mode
            $lblInstMode.Location = New-Object System.Drawing.Point($pad, 72)
            $radAllUsers.Location = New-Object System.Drawing.Point(85, 70)
            $radCurrentUser.Location = New-Object System.Drawing.Point(210, 70)

            # ListView: Footer (bottomPanel) yüksekliğini hesaba kat
            $lvTop = 105
            $lvW = ($fw - (2 * $pad))
            $appList.SetBounds($pad, $lvTop, $lvW, ($fh - $lvTop - $bottomPanel.Height - 5))
            
            # Auto-fill column 3 (Package Family)
            $fixedW = $appList.Columns[0].Width + $appList.Columns[1].Width + $appList.Columns[2].Width + $appList.Columns[4].Width
            $remainW = $appList.ClientSize.Width - $fixedW - 4
            if ($remainW -gt 100) { $appList.Columns[3].Width = $remainW }
            else { $appList.Columns[3].Width = -2 }

            # Bottom Panel Buttons (Relative to bottomPanel)
            $btnUpdate.SetBounds(($fpw - 135 - $pad), 12, 135, 30)
            $btnCancel.SetBounds(($btnUpdate.Left - 90 - $gap), 12, 90, 30)
            $updateProgress.SetBounds($pad, 20, ($btnCancel.Left - $pad - $gap), 14)
        }
        $updateForm.Add_Load(   { & $script:UpdateDialogLayout })
        $updateForm.Add_Resize( { & $script:UpdateDialogLayout })
        $contentPanel.Add_SizeChanged({ & $script:UpdateDialogLayout })
        $appList.Add_ItemChecked({
            $btnUpdate.Enabled = ($appList.CheckedItems.Count -gt 0)
        })

        # ── Sağ tık menüsü (appList için) ──────────────────────────────
        $dlgCtxMenu = New-Object System.Windows.Forms.ContextMenuStrip
        $dlgCtxMenu.Font = New-Object System.Drawing.Font("Segoe UI", 9)

        $dlgCtxCopyName     = New-Object System.Windows.Forms.ToolStripMenuItem
        $dlgCtxCopyPFN      = New-Object System.Windows.Forms.ToolStripMenuItem
        $dlgCtxCopyInstVer  = New-Object System.Windows.Forms.ToolStripMenuItem
        $dlgCtxCopyStoreVer = New-Object System.Windows.Forms.ToolStripMenuItem
        $dlgCtxCopyProdId   = New-Object System.Windows.Forms.ToolStripMenuItem
        $dlgCtxSep1         = New-Object System.Windows.Forms.ToolStripSeparator
        $dlgCtxOpenStore    = New-Object System.Windows.Forms.ToolStripMenuItem
        $dlgCtxSep2         = New-Object System.Windows.Forms.ToolStripSeparator
        $dlgCtxSelectItem   = New-Object System.Windows.Forms.ToolStripMenuItem
        $dlgCtxSep3         = New-Object System.Windows.Forms.ToolStripSeparator
        $dlgCtxUninstall    = New-Object System.Windows.Forms.ToolStripMenuItem

        $dlgCtxCopyName.Text     = if ($script:Lang -eq 'TR') { 'Uygulama Adını Kopyala' }    else { 'Copy App Name' }
        $dlgCtxCopyPFN.Text      = if ($script:Lang -eq 'TR') { 'Paket Ailesini Kopyala' }    else { 'Copy Package Family' }
        $dlgCtxCopyInstVer.Text  = if ($script:Lang -eq 'TR') { 'Yüklü Sürümü Kopyala' }     else { 'Copy Installed Version' }
        $dlgCtxCopyStoreVer.Text = if ($script:Lang -eq 'TR') { 'Mağaza Sürümünü Kopyala' }  else { 'Copy Store Version' }
        $dlgCtxCopyProdId.Text   = if ($script:Lang -eq 'TR') { 'Product ID Kopyala' }        else { 'Copy Product ID' }
        $dlgCtxOpenStore.Text    = if ($script:Lang -eq 'TR') { 'Microsoft Mağazada Aç' }     else { 'Open in Microsoft Store' }
        $dlgCtxSelectItem.Text   = if ($script:Lang -eq 'TR') { 'Seç / Kaldır' }             else { 'Select / Deselect' }
        $dlgCtxUninstall.Text      = T 'UninstallMenuItem'
        $dlgCtxUninstall.Font      = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
        $dlgCtxUninstall.ForeColor = [System.Drawing.Color]::FromArgb(180,30,30)

        $dlgCtxMenu.Items.AddRange(@(
            $dlgCtxCopyName, $dlgCtxCopyPFN, $dlgCtxCopyInstVer, $dlgCtxCopyStoreVer, $dlgCtxCopyProdId,
            $dlgCtxSep1, $dlgCtxOpenStore, $dlgCtxSep2, $dlgCtxSelectItem, $dlgCtxSep3, $dlgCtxUninstall
        ))

        $script:dlgCtxTarget = $null
        $appList.Add_MouseDown({
            param($s2,$e2)
            if ($e2.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
                $hit = $appList.HitTest($e2.X, $e2.Y)
                $script:dlgCtxTarget = if ($hit.Item) { $hit.Item.Selected = $true; $hit.Item } else { $null }
                if ($script:dlgCtxTarget) { $dlgCtxMenu.Show($appList, $e2.Location) }
            }
        })

        $dlgCtxCopyName.Add_Click({
            if ($script:dlgCtxTarget) {
                [System.Windows.Forms.Clipboard]::SetText($script:dlgCtxTarget.Text)
            }
        })
        $dlgCtxCopyPFN.Add_Click({
            if ($script:dlgCtxTarget -and $script:dlgCtxTarget.Tag) {
                [System.Windows.Forms.Clipboard]::SetText([string]$script:dlgCtxTarget.Tag.PackageFamilyName)
            }
        })
        $dlgCtxCopyInstVer.Add_Click({
            if ($script:dlgCtxTarget) {
                [System.Windows.Forms.Clipboard]::SetText($script:dlgCtxTarget.SubItems[1].Text)
            }
        })
        $dlgCtxCopyStoreVer.Add_Click({
            if ($script:dlgCtxTarget) {
                [System.Windows.Forms.Clipboard]::SetText($script:dlgCtxTarget.SubItems[2].Text)
            }
        })
        $dlgCtxCopyProdId.Add_Click({
            if ($script:dlgCtxTarget -and $script:dlgCtxTarget.Tag) {
                $pfn = [string]$script:dlgCtxTarget.Tag.PackageFamilyName
                $sourceUrl = ""
                $cleanName = ($pfn -split '_')[0]
                foreach ($p in $PackageList) {
                    if ($p.Identity.Trim() -eq $cleanName -or $p.Family.Trim() -match [regex]::Escape($cleanName)) {
                        $sourceUrl = $p.Family.Trim(); break
                    }
                }
                $res = Resolve-StoreProductId -StoreRef $pfn -SourceUrl $sourceUrl
                if ($res.Id -and $res.Id -ne "N/A") {
                    [System.Windows.Forms.Clipboard]::SetText($res.Id)
                    $msg = if ($script:Lang -eq 'TR') { "Product ID kopyalandı: $($res.Id)" } else { "Product ID copied: $($res.Id)" }
                    Show-Toast -Message $msg -Type "Info"
                } else {
                    $msg = if ($script:Lang -eq 'TR') { "Product ID bulunamadı." } else { "Product ID not found." }
                    Show-Toast -Message $msg -Type "Info"
                }
            }
        })
        $dlgCtxOpenStore.Add_Click({
            if ($script:dlgCtxTarget -and $script:dlgCtxTarget.Tag) {
                $pfn = [string]$script:dlgCtxTarget.Tag.PackageFamilyName
                $sourceUrl = ""
                $cleanName = ($pfn -split '_')[0]
                foreach ($p in $PackageList) {
                    if ($p.Identity.Trim() -eq $cleanName -or $p.Family.Trim() -match [regex]::Escape($cleanName)) {
                        $sourceUrl = $p.Family.Trim(); break
                    }
                }
                $res = Resolve-StoreProductId -StoreRef $pfn -SourceUrl $sourceUrl
                if ($res.Id -and $res.Id -ne "N/A") {
                    Start-Process "ms-windows-store://pdp/?productid=$($res.Id)"
                } else {
                    Start-Process "ms-windows-store://search/?query=$cleanName"
                }
            }
        })
        $dlgCtxSelectItem.Add_Click({
            if ($script:dlgCtxTarget) {
                $script:dlgCtxTarget.Checked = -not $script:dlgCtxTarget.Checked
            }
        })

        $dlgCtxUninstall.Add_Click({
            if (-not $script:dlgCtxTarget) { return }
            $target  = $script:dlgCtxTarget
            $appName = $target.Text
            $pfn     = if ($target.Tag) { [string]$target.Tag.PackageFamilyName } else { "" }
            if ([string]::IsNullOrWhiteSpace($pfn)) { return }

            # Confirmation dialog (themed, matches app style)
            $confirmMsg = (T 'UninstallConfirm') -f $appName
            $res = Show-ConfirmDialog -Message $confirmMsg -Title (T 'UninstallTitle') `
                -YesText (T 'UninstallYes') -NoText (T 'UninstallNo') -Owner $updateForm `
                -IconType 'Warning'
            if ($res -ne [System.Windows.Forms.DialogResult]::Yes) { return }

            $lblFetchStatus.Text = (T 'UninstallInProgress') -f $appName
            $lblFetchStatus.ForeColor = [System.Drawing.Color]::DarkOrange
            [System.Windows.Forms.Application]::DoEvents()

            # Show splash during uninstall (same pattern as fetch)
            Show-Splash -Message ((T 'UninstallSplashMsg') -f $appName)
            [System.Windows.Forms.Application]::DoEvents()

            $removedAny = $false
            $errorList  = [System.Collections.ArrayList]@()

            try {
                # 1) Remove installed package(s) matching this PFN (AllUsers first, then current user fallback)
                try {
                    $pkgs = @(Get-AppxPackage -AllUsers -PackageTypeFilter Main -ErrorAction SilentlyContinue |
                        Where-Object { $_.PackageFamilyName -eq $pfn })
                    foreach ($pkg in $pkgs) {
                        try {
                            Remove-AppxPackage -Package $pkg.PackageFullName -AllUsers -ErrorAction Stop
                            $removedAny = $true
                        } catch {
                            try {
                                Remove-AppxPackage -Package $pkg.PackageFullName -ErrorAction Stop
                                $removedAny = $true
                            } catch {
                                [void]$errorList.Add($_.Exception.Message)
                            }
                        }
                    }
                } catch { [void]$errorList.Add($_.Exception.Message) }

                # 2) Remove provisioned entry so the app does not reinstall for new users
                try {
                    $pfnBase = ($pfn -split '_')[0]
                    $prov = @(Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue |
                        Where-Object { $_.PackageName -and (($_.PackageName -split '_')[0] -eq $pfnBase) })
                    foreach ($pp in $prov) {
                        try {
                            Remove-AppxProvisionedPackage -Online -PackageName $pp.PackageName -ErrorAction Stop | Out-Null
                            $removedAny = $true
                        } catch {
                            [void]$errorList.Add($_.Exception.Message)
                        }
                    }
                } catch {}

                # Re-check: is anything still installed under this PFN?
                $stillInstalled = $false
                try {
                    $check = @(Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue | Where-Object { $_.PackageFamilyName -eq $pfn })
                    if ($check.Count -gt 0) { $stillInstalled = $true }
                } catch {}
            } finally {
                Hide-Splash
            }

            if (-not $stillInstalled) {
                try { $appList.Items.Remove($target) } catch {}
                try {
                    $script:allAppRows = @($script:allAppRows | Where-Object { $_.PackageFamilyName -ne $pfn })
                } catch {}
                $lblCount.Text = (T 'DlgAppsFound') -f $script:allAppRows.Count
                $lblFetchStatus.Text = (T 'UninstallSuccess') -f $appName
                $lblFetchStatus.ForeColor = [System.Drawing.Color]::ForestGreen
            } else {
                $errText = if ($errorList.Count -gt 0) { $errorList[0] } else { "System-protected or access denied" }
                if ($errText.Length -gt 80) { $errText = $errText.Substring(0,80) + "..." }
                $lblFetchStatus.Text = (T 'UninstallFailed') -f $errText
                $lblFetchStatus.ForeColor = [System.Drawing.Color]::Firebrick
            }
            $script:dlgCtxTarget = $null
        })
        # ── Sağ tık menüsü sonu ─────────────────────────────────────────

        $contentPanel.Controls.Add($appList)

        $script:allAppRows = $mergedApps
        # Track which PFNs were auto-checked by the update-available logic. Anything
        # checked at the dialog close time that's NOT in this set was manually forced
        # by the user — we'll honor their intent even if it's "already up to date".
        $script:autoCheckedPFNs = @{}
        function Populate-AppList {
            param([string]$filter = "")
            $appList.BeginUpdate()
            $appList.Items.Clear()
            foreach ($app in $script:allAppRows) {
                if ($filter -ne "" -and $filter -ne "Search..." -and
                    $app.Name -notmatch [regex]::Escape($filter) -and
                    $app.PackageFamilyName -notmatch [regex]::Escape($filter)) { continue }
                # Determine display store version
                $storeVer = if ($app.StoreVersion) { $app.StoreVersion } else { $script:spinnerFrames[0] }
                # If smart-compare says same release but numbers differ, show note
                if ($app.StoreVersion -and $app.StoreVersion -ne "N/A" -and $app.StoreVersion -ne "...") {
                    try {
                        $iv3 = [Version]$app.Version
                        $sv3 = [Version]$app.StoreVersion
                        if ([Math]::Abs($iv3.Major - $sv3.Major) -gt 100 -and $iv3.Minor -eq $sv3.Minor) {
                            $storeVer = "$($app.StoreVersion) (= installed)"
                        }
                    } catch {}
                }
                $item = New-Object System.Windows.Forms.ListViewItem([string]$app.Name)
                $item.SubItems.Add([string]$app.Version)
                $item.SubItems.Add($storeVer)
                $item.SubItems.Add([string]$app.PackageFamilyName)
                $item.SubItems.Add([string]$app.Architecture)
                $item.Tag = $app
                $autoChecked = $false
                # Color & checkbox: green+checked if update available, gray+unchecked if current
                if ($app.StoreVersion -and $app.StoreVersion -ne "N/A" -and $app.StoreVersion -ne "...") {
                    try {
                        $iv2 = [Version]$app.Version
                        $sv2 = [Version]$app.StoreVersion
                        # Smart compare: if major versions differ by >100, compare by Minor (build sprint)
                        $isCurrentOrNewer = if ([Math]::Abs($iv2.Major - $sv2.Major) -gt 100) {
                            $iv2.Minor -ge $sv2.Minor
                        } else {
                            $iv2 -ge $sv2
                        }
                        if ($isCurrentOrNewer) {
                            $item.BackColor = [System.Drawing.Color]::FromArgb(220, 248, 220) # Güncel: Hafif Yeşil
                            $item.Checked   = $false
                        } else {
                            $item.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 156) # Güncelleme: Hafif Turuncu/Sarı
                            $item.Checked   = $true
                            $autoChecked    = $true
                        }
                    } catch { $item.Checked = $true; $autoChecked = $true }
                } else {
                    # Unknown store version (N/A or still fetching) — default UNCHECKED
                    # so that N/A rows don't auto-participate. User must manually check to include.
                    $item.Checked = $false
                }
                # Record the INITIAL check state on the row object itself.
                # At dialog close we compare final state to this to detect user intent.
                $app | Add-Member -NotePropertyName InitiallyChecked -NotePropertyValue $item.Checked -Force
                if ($autoChecked) {
                    $script:autoCheckedPFNs[$app.PackageFamilyName] = $true
                }
                $appList.Items.Add($item) | Out-Null
            }
                    $appList.EndUpdate()
        }
        Populate-AppList

        $searchBox.Add_GotFocus({
            if ($searchBox.Text -eq "Search...") { $searchBox.Text = ""; $searchBox.ForeColor = [System.Drawing.SystemColors]::WindowText }
        })
        $searchBox.Add_LostFocus({
            if ($searchBox.Text -eq "") { $searchBox.Text = "Search..."; $searchBox.ForeColor = [System.Drawing.Color]::Gray }
        })
        $searchBox.Add_TextChanged({ Populate-AppList -filter $searchBox.Text })
        $script:chkAllUpdating = $false
        $chkAll.Add_CheckedChanged({
            if ($script:chkAllUpdating) { return }
            foreach ($i2 in $appList.Items) {
                $i2.Checked = $chkAll.Checked
            }
            $btnUpdate.Enabled = ($appList.CheckedItems.Count -gt 0)
        })

        $updateForm.AcceptButton = $btnUpdate
        $updateForm.CancelButton = $btnCancel

        # Fetch Store versions in background after form opens
        # Define version fetch function at script scope so event handlers can access it
        $script:FetchAppVersions = $null  # will be set below

        $updateForm.Add_Shown({
            # Lock/unlock update dialog controls during fetch
            # Store UI refs for timer access
            $script:dlg_searchBox  = $searchBox
            $script:dlg_chkAll     = $chkAll
            $script:dlg_ringCombo  = $ringCombo
            $script:dlg_btnUpdate  = $btnUpdate
            $script:dlg_appList    = $appList
            $script:dlg_updateForm = $updateForm

            $script:SetDialogBusy = {
                param([bool]$Busy, [string]$Msg = "")
                $script:dlg_searchBox.Enabled = -not $Busy
                $script:dlg_chkAll.Enabled    = -not $Busy
                $script:dlg_ringCombo.Enabled = -not $Busy
                $script:dlg_btnUpdate.Enabled = if ($Busy) { $false } else { $script:dlg_appList.CheckedItems.Count -gt 0 }
                if ($Busy) {
                    $script:splashOwner = $script:dlg_updateForm
                    Show-Splash -Message $(if ($Msg) { $Msg } else { T 'DlgStoreLoading' })
                } else {
                    Hide-Splash
                    $script:splashOwner = $null
                }
                [System.Windows.Forms.Application]::DoEvents()
            }
            function Set-DialogBusy { param([bool]$Busy,[string]$Msg="") & $script:SetDialogBusy $Busy $Msg }

            $script:FetchAppVersions = {
                param([string]$Ring)
                if ($script:pollTimer) { try { $script:pollTimer.Stop() } catch {} }
                $script:fetchCount = 0
                $script:fetchTotal = $script:allAppRows.Count
                $script:storeVersionResults = [System.Collections.Concurrent.ConcurrentDictionary[string,string]]::new()

                $rsPool = [RunspaceFactory]::CreateRunspacePool(1, 4)
                $rsPool.Open()
                $script:rsJobs = [System.Collections.ArrayList]::new()

                foreach ($app in ($script:allAppRows | Select-Object Name, PackageFamilyName)) {
                    $ps = [PowerShell]::Create()
                    $ps.RunspacePool = $rsPool
                    [void]$ps.AddScript({
                        param($pfn, $ring, $resultDict)
                        function Do-Fetch { param($p,$r)
                            try {
                                Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue
                                $URI = "https://store.rg-adguard.net/api/GetFiles"
                                # Manual URL encode without System.Web dependency
                                $encoded = [Uri]::EscapeDataString($p)
                                $body = "type=PackageFamilyName&url=$encoded&ring=$r&lang=en-US"
                                $bb = [System.Text.Encoding]::UTF8.GetBytes($body)
                                $req = [System.Net.HttpWebRequest]::Create($URI)
                                $req.Method = "POST"
                                $req.ContentType = "application/x-www-form-urlencoded"
                                $req.ContentLength = $bb.Length
                                $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
                                $req.Referer = "https://store.rg-adguard.net/"
                                $req.Accept = "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
                                $req.Timeout = 60000
                                [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
                                $rs2 = $req.GetRequestStream()
                                $rs2.Write($bb, 0, $bb.Length)
                                $rs2.Close()
                                $resp = $req.GetResponse()
                                $rdr = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
                                $h = $rdr.ReadToEnd()
                                $rdr.Close(); $resp.Close()
                                return $h
                            } catch { return "" }
                        }
                        function Best-Ver { param($html)
                            $bestV = [Version]"0.0.0.0"; $isBndl = $false
                            $links = [regex]::Matches($html,'<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
                            foreach ($lk in $links) {
                                $fn = $lk.Groups[2].Value
                                if ($fn -match 'BlockMap|\.eappx|\.emsix') { continue }
                                if ($fn -notmatch '\.(appx|appxbundle|msix|msixbundle)$') { continue }
                                $pb = ($fn -split '_')[0]
                                if ($pb -match 'VCLibs|NET\.Native|WinJS|UI\.Xaml|WinAppRuntime|WindowsAppRuntime') { continue }
                                $pp = $fn -split '_'; if ($pp.Count -lt 2) { continue }
                                try { $v=[Version]$pp[1]; $ib=$fn -match '\.(appxbundle|msixbundle)$'
                                    if (($ib -and -not $isBndl) -or ($ib -eq $isBndl -and $v -gt $bestV)) { $bestV=$v; $isBndl=$ib }
                                } catch {}
                            }
                            return $bestV
                        }
                        $h1 = Do-Fetch -p $pfn -r $ring
                        $v1 = Best-Ver -html $h1
                        if ($v1 -eq [Version]"0.0.0.0" -and $ring -ne "Retail") {
                            $h2 = Do-Fetch -p $pfn -r "Retail"
                            $v1 = Best-Ver -html $h2
                        }
                        $sv = if ($v1 -gt [Version]"0.0.0.0") { $v1.ToString() } else { "N/A" }
                        $resultDict.TryAdd($pfn, $sv) | Out-Null
                    })
                    [void]$ps.AddParameters(@{ pfn=$app.PackageFamilyName; ring=$Ring; resultDict=$script:storeVersionResults })
                    $handle = $ps.BeginInvoke()
                    [void]$script:rsJobs.Add([PSCustomObject]@{ PS=$ps; Handle=$handle; PFN=$app.PackageFamilyName })
                }

                $script:pollTimer = New-Object System.Windows.Forms.Timer
                $script:pollTimer.Interval = 250
                # Capture UI references in script scope for timer access
                $script:ui_lblFetchStatus = $lblFetchStatus
                $script:ui_searchBox      = $searchBox
                $script:ui_ringCombo      = $ringCombo
                $script:ui_updateProgress = $updateProgress
                $script:appListRef        = $appList
                $script:ui_chkAll         = $chkAll
                $script:ui_PopulateAppList = {
                    param([string]$filter='')
                    $al = $script:appListRef
                    if (-not $al) { return }
                    $al.BeginUpdate()
                    $al.Items.Clear()
                    foreach ($app in $script:allAppRows) {
                        if ($filter -ne "" -and $filter -ne "Search..." -and
                            $app.Name -notmatch [regex]::Escape($filter) -and
                            $app.PackageFamilyName -notmatch [regex]::Escape($filter)) { continue }
                        $storeVer = if ($app.StoreVersion) { $app.StoreVersion } else { $script:spinnerFrames[$script:spinnerIdx] }
                        try {
                            if ($app.StoreVersion -and $app.StoreVersion -ne "N/A" -and $app.StoreVersion -ne "...") {
                                $iv3 = [Version]$app.Version; $sv3 = [Version]$app.StoreVersion
                                if ([Math]::Abs($iv3.Major - $sv3.Major) -gt 100 -and $iv3.Minor -eq $sv3.Minor) {
                                    $storeVer = "$($app.StoreVersion) (= installed)"
                                }
                            }
                        } catch {}
                        $item = New-Object System.Windows.Forms.ListViewItem([string]$app.Name)
                        $item.SubItems.Add([string]$app.Version)
                        $item.SubItems.Add($storeVer)
                        $item.SubItems.Add([string]$app.PackageFamilyName)
                        $item.SubItems.Add([string]$app.Architecture)
                        $item.Tag = $app
                        if ($app.StoreVersion -and $app.StoreVersion -ne "N/A" -and $app.StoreVersion -ne "...") {
                            try {
                                $iv2 = [Version]$app.Version; $sv2 = [Version]$app.StoreVersion
                                $isCurrentOrNewer = if ([Math]::Abs($iv2.Major - $sv2.Major) -gt 100) { $iv2.Minor -ge $sv2.Minor } else { $iv2 -ge $sv2 }
                                if ($isCurrentOrNewer) { $item.ForeColor = [System.Drawing.Color]::Gray; $item.Checked = $false }
                                else { $item.ForeColor = [System.Drawing.Color]::FromArgb(0,120,0); $item.Checked = $true }
                            } catch { $item.Checked = $true }
                        } else { $item.Checked = $true }
                        $al.Items.Add($item) | Out-Null
                    }
                    $al.EndUpdate()
                }

                $script:pollTimer.Add_Tick({
                    # Update spinner animation
                    $script:spinnerIdx = ($script:spinnerIdx + 1) % $script:spinnerFrames.Length
                    $currentSpinner = $script:spinnerFrames[$script:spinnerIdx]
                    foreach ($lviR in $script:appListRef.Items) {
                        if ($lviR.SubItems[2].Text -match '[⠋⠙⠹⠸⠼⠴⠦⠧⠇⠏]') {
                            $lviR.SubItems[2].Text = $currentSpinner
                        }
                    }

                    $done = @($script:rsJobs | Where-Object { $_.Handle.IsCompleted })
                    foreach ($job in $done) {
                        if ($script:storeVersionResults.ContainsKey($job.PFN)) {
                            $sv2 = $script:storeVersionResults[$job.PFN]
                            $ma = $script:allAppRows | Where-Object { $_.PackageFamilyName -eq $job.PFN } | Select-Object -First 1
                            if ($ma) { $ma | Add-Member -NotePropertyName StoreVersion -NotePropertyValue $sv2 -Force }
                        }
                        try { $job.PS.EndInvoke($job.Handle) } catch {}
                        try { $job.PS.Dispose() } catch {}
                        [void]$script:rsJobs.Remove($job)
                        $script:fetchCount++
                        $script:ui_lblFetchStatus.Text = "[$($script:fetchCount)/$($script:fetchTotal)] " + (T 'StatusFetching').Replace("...","")
                        $script:ui_lblFetchStatus.ForeColor = [System.Drawing.Color]::Gray
                        if ($script:ui_updateProgress -and $script:fetchTotal -gt 0) {
                            $script:ui_updateProgress.Value = [Math]::Round(($script:fetchCount / $script:fetchTotal) * 100)
                        }
                        # In-place update: only update the row that just loaded
                        if ($script:appListRef) {
                            $pfnDone = $job.PFN
                            $appRowDone = $script:allAppRows | Where-Object { $_.PackageFamilyName -eq $pfnDone } | Select-Object -First 1
                            foreach ($lviRow in $script:appListRef.Items) {
                                if ($lviRow.Tag -and $lviRow.Tag.PackageFamilyName -eq $pfnDone) {
                                    $svDone = if ($appRowDone) { $appRowDone.StoreVersion } else { "N/A" }
                                    if ($svDone -and $svDone -ne "N/A" -and $svDone -ne "...") {
                                        try {
                                            $iv2 = [Version]$lviRow.SubItems[1].Text
                                            $sv2 = [Version]$svDone
                                            $isNewer = if ([Math]::Abs($iv2.Major-$sv2.Major) -gt 100) { $sv2.Minor -gt $iv2.Minor } else { $sv2 -gt $iv2 }
                                            $dispVer = if ([Math]::Abs($iv2.Major-$sv2.Major) -gt 100 -and $iv2.Minor -eq $sv2.Minor) { "$svDone (= installed)" } else { $svDone }
                                            $lviRow.SubItems[2].Text = $dispVer
                                            if ($isNewer) { $lviRow.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 156); $lviRow.Checked=$true }
                                            else { $lviRow.BackColor = [System.Drawing.Color]::FromArgb(220, 248, 220); $lviRow.Checked=$false }
                                        } catch { $lviRow.SubItems[2].Text = $svDone }
                                    } else {
                                        $lviRow.SubItems[2].Text = if ($svDone) { $svDone } else { "..." }
                                    }
                                    break
                                }
                            }
                        }
                    }
                    if ($script:rsJobs.Count -eq 0) {
                        $script:pollTimer.Stop()
                        if ($script:ui_updateProgress) { $script:ui_updateProgress.Value = 100 }
                        & $script:SetDialogBusy $false
                        $script:ui_lblFetchStatus.Text = ((T 'DlgStoreLoaded') -f $script:ui_ringCombo.SelectedItem)
                        # Update count label with pending updates
                        $pending = 0
                        foreach ($appRow in $script:allAppRows) {
                            if ($appRow.StoreVersion -and $appRow.StoreVersion -ne "N/A" -and $appRow.StoreVersion -ne "...") {
                                try {
                                    $iv = [Version]$appRow.Version; $sv = [Version]$appRow.StoreVersion
                                    $needsUpdate = if ([Math]::Abs($iv.Major - $sv.Major) -gt 100) { $iv.Minor -lt $sv.Minor } else { $iv -lt $sv }
                                    if ($needsUpdate) { $pending++ }
                                } catch {}
                            }
                        }
                        if ($script:updateLblCount) {
                            $script:updateLblCount.Text = ((T 'DlgAppsFound') -f $script:allAppRows.Count) + "  |  $pending " + (T 'StatusDepWord')
                        }
                        $script:ui_lblFetchStatus.ForeColor = [System.Drawing.Color]::DarkGreen
                        # Final pass: update any remaining "..." rows
                        if ($script:appListRef) {
                            foreach ($lviRow in $script:appListRef.Items) {
                                if ($lviRow.SubItems[2].Text -eq "...") {
                                    $appTag = $lviRow.Tag
                                    if ($appTag -and $appTag.PackageFamilyName) {
                                        $appRowF = $script:allAppRows | Where-Object { $_.PackageFamilyName -eq $appTag.PackageFamilyName } | Select-Object -First 1
                                        if ($appRowF -and $appRowF.StoreVersion) {
                                            $svF = $appRowF.StoreVersion
                                            $lviRow.SubItems[2].Text = $svF
                                            if ($svF -ne "N/A") {
                                                try {
                                                    $iv2 = [Version]$lviRow.SubItems[1].Text
                                                    $sv2 = [Version]$svF
                                                    $isNewer = if ([Math]::Abs($iv2.Major-$sv2.Major) -gt 100) { $sv2.Minor -gt $iv2.Minor } else { $sv2 -gt $iv2 }
                                                    if ($isNewer) { $lviRow.BackColor = [System.Drawing.Color]::FromArgb(255, 235, 156); $lviRow.Checked=$true }
                                                    else { $lviRow.BackColor = [System.Drawing.Color]::FromArgb(220, 248, 220); $lviRow.Checked=$false }
                                                } catch {}
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        # Update Select All checkbox state without triggering event
                        $script:chkAllUpdating = $true
                        $anyChecked = (@($script:appListRef.Items | Where-Object { $_.Checked }).Count -gt 0)
                        $script:ui_chkAll.Checked = $anyChecked
                        $script:chkAllUpdating = $false
                        $btnUpdate.Enabled = (@($script:appListRef.CheckedItems).Count -gt 0)
                    }
                })
                $script:pollTimer.Start()
            }

            # Initial fetch
            $initRing = switch ($ringCombo.SelectedItem) {
                "Retail"  { "Retail" }; "Preview" { "RP" }; "Fast" { "WIF" }; "Slow" { "WIS" }; default { "Retail" }
            }
            & $script:SetDialogBusy $true (T 'DlgStoreLoading')
            & $script:FetchAppVersions -Ring $initRing

            # Ring change handler - now FetchAppVersions is in script scope
            $btnRefresh.Add_Click({
            $script:allAppRows | ForEach-Object {
                $_ | Add-Member -NotePropertyName StoreVersion -NotePropertyValue $null -Force
            }
            # Reset all rows to "..."
            if ($script:appListRef) {
                foreach ($lviR in $script:appListRef.Items) {
                    $lviR.SubItems[2].Text = "..."
                    $lviR.ForeColor = [System.Drawing.Color]::FromKnownColor([System.Drawing.KnownColor]::WindowText)
                }
            }
            $refreshRing = switch ($ringCombo.SelectedItem) {
                "Retail"{"Retail"};"Preview"{"RP"};"Fast"{"WIF"};"Slow"{"WIS"};default{"Retail"}
            }
            $lblFetchStatus.Text = T 'DlgStoreLoading'
            $lblFetchStatus.ForeColor = [System.Drawing.Color]::Gray
            & $script:SetDialogBusy $true (T 'DlgStoreLoading')
            & $script:FetchAppVersions -Ring $refreshRing
        })

        $ringCombo.Add_SelectedIndexChanged({
                $newRing = switch ($ringCombo.SelectedItem) {
                    "Retail"  { "Retail" }; "Preview" { "RP" }; "Fast" { "WIF" }; "Slow" { "WIS" }; default { "Retail" }
                }
                $script:allAppRows | ForEach-Object {
                    $_ | Add-Member -NotePropertyName StoreVersion -NotePropertyValue $null -Force
                }
                if ($script:ui_updateProgress) { $script:ui_updateProgress.Value = 0 }
                $lblFetchStatus.Text = T 'DlgStoreLoading'
                $lblFetchStatus.ForeColor = [System.Drawing.Color]::Gray
                Populate-AppList -filter $searchBox.Text
                & $script:SetDialogBusy $true "Fetching Store versions ($($ringCombo.SelectedItem))..."
                & $script:FetchAppVersions -Ring $newRing
            })
        })
        $updateForm.ShowInTaskbar = $true
        # Hide main form while the installed-apps dialog is shown so the user sees a single window.
        # Sync any location/size change back to main form so it reopens where the user left it.
        $form.Hide()
        try {
            $dlgResult = $updateForm.ShowDialog()
        } finally {
            # Restore main form at the position the installed-apps dialog was left in
            try {
                $form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
                $form.Location = $updateForm.Location
                $form.Size     = $updateForm.Size
            } catch {}
            $form.Show()
            $form.BringToFront()
            $form.Activate()
        }
        if ($dlgResult -ne [System.Windows.Forms.DialogResult]::OK) {
            $statusLabel.Text = T 'StatusReady'
            return
        }

        $selectedRows = @($appList.Items | Where-Object { $_.Checked } | ForEach-Object {
            $rowObj = $_.Tag
            # Detect user intent: if the FINAL checked state differs from the INITIAL checked state
            # (recorded during Populate-AppList), the user manually intervened. That forces the
            # download/install loop to bypass "already up to date" skip and honor the choice.
            # Also: if initial was unchecked (N/A or up-to-date) and user checked it, that's force.
            $initChecked = $false
            if ($rowObj.PSObject.Properties.Name -contains 'InitiallyChecked') {
                $initChecked = [bool]$rowObj.InitiallyChecked
            }
            # Force = user clicked "Update Selected", so always honor the selection
            # and bypass the "already up to date" skip logic for every checked item.
            $isUserForced = $true
            # Also force when auto-check logic flagged it as current (up-to-date) and user left it unchecked-then-rechecked
            # Simpler rule: anything the user DIFFERS from the default gets flagged as forced.
            $rowObj | Add-Member -NotePropertyName UserForced -NotePropertyValue $isUserForced -Force
            $rowObj
        })
        if ($selectedRows.Count -eq 0) {
            Show-Toast -Message (T 'ErrNoSelection') -Type "Warning"
            return
        }

        Set-UIBusy $true -Msg (T 'InstallSplashMsg')

        $updateAllUsers = $radAllUsers.Checked

        $selectedArch = if ($archX64.Checked) { "x64" } elseif ($archX86.Checked) { "x86" } elseif ($archArm64.Checked) { "ARM64" } else { "ARM" }
        $selectedRing = switch ($ringCombo.SelectedItem) {
            "Retail"  { "Retail" }
            "Preview" { "RP" }
            "Fast"    { "WIF" }
            "Slow"    { "WIS" }
            default   { "Retail" }
        }

        $downloadPath = Join-Path ([Environment]::GetFolderPath("Desktop")) "StoreDownload"
        if (-not (Test-Path $downloadPath)) { New-Item -ItemType Directory -Path $downloadPath | Out-Null }

        $listView.Items.Clear()
        $totalApps=$selectedRows.Count; $currentApp=0; $successCount=0; $failedCount=0; $skippedCount=0
        Initialize-WebRequestConfig

        function Download-StoreFile {
            param([string]$Url,[string]$Dest,$Lvi)
            if (Test-Path $Dest) { return $true }
            try {
                $req=[System.Net.HttpWebRequest]::Create($Url)
                $req.UserAgent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
                $resp=$req.GetResponse(); $total=$resp.ContentLength
                $rs=$resp.GetResponseStream(); $fs=[System.IO.File]::Create($Dest)
                $buf=New-Object byte[] 65536; $dl=0
                while (($r=$rs.Read($buf,0,$buf.Length)) -gt 0) {
                    $fs.Write($buf,0,$r); $dl+=$r
                    if ($Lvi -and $total -gt 0) {
                        $pct=[Math]::Round(($dl/$total)*100)
                        $Lvi.SubItems[3].Text="$([Math]::Round($dl/1MB,1)) / $([Math]::Round($total/1MB,1)) MB ($pct%)"
                        [System.Windows.Forms.Application]::DoEvents()
                    }
                }
                $fs.Close(); $rs.Close(); $resp.Close(); return $true
            } catch {
                if ($fs) { try { $fs.Close() } catch {} }
                Remove-Item $Dest -Force -ErrorAction SilentlyContinue; return $false
            }
        }

        $archPriority = @{}
        $archPriority[$selectedArch]=3; $archPriority['neutral']=2; $archPriority['x86']=1; $archPriority['other']=0


        function Compare-AppVersions {
            param([string]$Installed, [string]$Store)
            try {
                $iv = [Version]$Installed
                $sv = [Version]$Store
                # If major versions differ by a large factor (e.g. 11 vs 2022),
                # it's a version numbering change - compare by Minor (build sprint)
                if ([Math]::Abs($iv.Major - $sv.Major) -gt 100) {
                    # Compare by Minor component (e.g. 2601 == 2601 -> same release)
                    if ($iv.Minor -eq $sv.Minor) { return 0 }   # same
                    if ($iv.Minor -gt $sv.Minor) { return 1 }   # installed newer
                    return -1                                     # store newer
                }
                return $iv.CompareTo($sv)
            } catch { return -2 }  # unknown - treat as needs update
        }

        foreach ($row in $selectedRows) {
            $currentApp++
            $appName=$row.Name; $pfn=$row.PackageFamilyName; $curVerStr=$row.Version
            $statusLabel.Text="[$currentApp/$totalApps] Fetching: $appName"
            $progressBar.Value=[math]::Round(($currentApp/$totalApps)*100)
            [System.Windows.Forms.Application]::DoEvents()

            try {
                $html=Get-StorePackages -url $pfn -type "PackageFamilyName" -ring $selectedRing
                $links=[regex]::Matches($html,'<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
                if ($links.Count -eq 0) {
                    # No links at all — still show a row so the user knows we tried
                    $skippedCount++
                    $lsN = New-Object System.Windows.Forms.ListViewItem($appName)
                    $lsN.SubItems.Add($curVerStr); $lsN.SubItems.Add("-")
                    $lsN.SubItems.Add("Not available in Store ($selectedRing ring)")
                    $lsN.Tag = [PSCustomObject]@{ PackageFamilyName=$pfn; AppName=$appName }
                    $listView.Items.Add($lsN) | Out-Null
                    continue
                }

                # Collect candidates from current ring
                $allMainCandidates = [System.Collections.ArrayList](Get-MainCandidatesFromHtml -Html $html -Arch $selectedArch)
                $availablePkgs = Get-DepPackagesFromHtml -Html $html -Arch $selectedArch

                # Skip / version check
                $skipPat='LanguageExperiencePack|LanguageFeatures|WinAppRuntime|WindowsAppRuntime|MicrosoftCorporationII\.WinAppRuntime|SecHealthUI|SecHealth|DesktopAppInstaller|Microsoft\.Copilot|Microsoft\.549981C3F5F10'
                if (($pfn -match $skipPat) -or ($appName -match $skipPat)) {
                    $skippedCount++
                    $ls=New-Object System.Windows.Forms.ListViewItem($appName)
                    $ls.SubItems.Add($curVerStr); $ls.SubItems.Add("-")
                    $ls.SubItems.Add("Skipped (system package)")
                    $ls.Tag = [PSCustomObject]@{ PackageFamilyName=$pfn; AppName=$appName }
                    $listView.Items.Add($ls) | Out-Null; continue
                }

                if ($allMainCandidates.Count -eq 0) {
                    # HTML had links but none matched the arch filter.
                    # Try pass-2 fallback: ignore arch and take any appxbundle/msixbundle
                    $fallbackCands = @()
                    $allLinks2 = [regex]::Matches($html,'<a[^>]*href="([^"]*)"[^>]*>([^<]*)</a>')
                    $depPat2 = 'VCLibs|NET\.Native|WinJS|UI\.Xaml|WinAppRuntime|WindowsAppRuntime'
                    foreach ($lnk in $allLinks2) {
                        $fn2 = [System.Web.HttpUtility]::HtmlDecode(($lnk.Groups[2].Value -replace '<[^>]*>','').Trim())
                        if ($fn2 -match 'BlockMap|\.eappx|\.emsix') { continue }
                        if ($fn2 -notmatch '\.(appxbundle|msixbundle|appx|msix|exe|msi)$') { continue }
                        $pb2 = ($fn2 -split '_')[0]; if ($pb2 -match $depPat2) { continue }
                        $pts2 = $fn2 -split '_'; if ($pts2.Count -lt 2) { continue }
                        try {
                            $v2 = [Version]$pts2[1]
                            $fallbackCands += [PSCustomObject]@{
                                Version=$v2; IsBundle=($fn2 -match '\.(appxbundle|msixbundle)$')
                                FileName=$fn2; Url=$lnk.Groups[1].Value
                            }
                        } catch { continue }
                    }
                    $fallbackCands = @($fallbackCands | Sort-Object @{E={$_.IsBundle};Descending=$true},@{E={$_.Version};Descending=$true})
                    if ($fallbackCands.Count -gt 0) {
                        # Use neutral/any-arch candidates as fallback
                        $allMainCandidates = [System.Collections.ArrayList]@($fallbackCands)
                    } else {
                        $skippedCount++
                        $lsNA = New-Object System.Windows.Forms.ListViewItem($appName)
                        $lsNA.SubItems.Add($curVerStr); $lsNA.SubItems.Add("-")
                        $lsNA.SubItems.Add("No $selectedArch package available in Store")
                        $lsNA.Tag = [PSCustomObject]@{ PackageFamilyName=$pfn; AppName=$appName }
                        $listView.Items.Add($lsNA) | Out-Null
                        continue
                    }
                }
                $bestVersion = $allMainCandidates[0].Version

                # ─── "Already up to date" auto-skip ONLY when the dialog's own selection
                # logic auto-checked this item (green). If the user manually checked it
                # (e.g. to force a reinstall), RESPECT THAT and proceed to install.
                $userForced = $false
                if ($row.PSObject.Properties.Name -contains 'UserForced') {
                    $userForced = [bool]$row.UserForced
                }
                $knownStoreVer = $null
                if ($row.PSObject.Properties.Name -contains 'StoreVersion' -and $row.StoreVersion -and $row.StoreVersion -ne 'N/A') {
                    try { $knownStoreVer = [Version]$row.StoreVersion } catch {}
                }
                $isUpToDate = $false
                try {
                    $compareVerStr = if ($knownStoreVer) { $knownStoreVer.ToString() } else { $bestVersion.ToString() }
                    $cmpResult = Compare-AppVersions -Installed $curVerStr -Store $compareVerStr
                    if ($cmpResult -ge 0) { $isUpToDate = $true }
                } catch {}
                if ($isUpToDate -and -not $userForced) {
                    $skippedCount++
                    $lu=New-Object System.Windows.Forms.ListViewItem($appName)
                    $lu.SubItems.Add($curVerStr); $lu.SubItems.Add("-")
                    $lu.SubItems.Add("Already up to date (v$curVerStr)")
                    $lu.Tag = [PSCustomObject]@{ PackageFamilyName=$pfn; AppName=$appName }
                    $listView.Items.Add($lu) | Out-Null; continue
                }

                $appFolder=Join-Path $downloadPath ($appName -replace '[\\/:*?"<>|]','_')
                if (-not (Test-Path $appFolder)) { New-Item -ItemType Directory -Path $appFolder | Out-Null }
                $currentBuild = [System.Environment]::OSVersion.Version.Build

                # ── ATTEMPT INSTALL WITH FALLBACK (same ring candidates, then other rings) ──
                $lvi = $null
                $finalInstalled = $false
                $triedRings = @($selectedRing)
                $otherRings = @("Retail","RP","WIF","WIS") | Where-Object { $_ -ne $selectedRing }
                $candidateQueue = [System.Collections.ArrayList]@($allMainCandidates)
                $currentDepPkgs = $availablePkgs
                $ringSearchDone = $false

                while ($candidateQueue.Count -gt 0) {
                    $candidate = $candidateQueue[0]
                    $candidateQueue.RemoveAt(0)
                    $cFn = $candidate.FileName; $cUrl = $candidate.Url; $cVer = $candidate.Version
                    $cDest = Join-Path $appFolder $cFn

                    # Skip versions not newer than installed — BUT if the user manually forced
                    # this row (it wasn't auto-checked), honor their choice and proceed anyway.
                    if (-not $userForced) {
                        try {
                            $cmpInst = Compare-AppVersions -Installed $curVerStr -Store $cVer.ToString()
                            if ($cmpInst -ge 0) { continue }
                        } catch {}
                    }

                    # Create or update LVI
                    if (-not $lvi) {
                        $lvi=New-Object System.Windows.Forms.ListViewItem($cFn)
                        $lvi.SubItems.Add($cVer.ToString()); $lvi.SubItems.Add("..."); $lvi.SubItems.Add("Downloading...")
                        $lvi.Tag = [PSCustomObject]@{ Url=$cUrl; StoreRef=$pfn }
                        $listView.Items.Add($lvi) | Out-Null
                        $lvi.Checked=$true
                    } else {
                        $lvi.Text = $cFn; $lvi.SubItems[1].Text = $cVer.ToString()
                        $lvi.SubItems[2].Text = "..."; $lvi.SubItems[3].Text = "Downloading..."
                    }
                    [System.Windows.Forms.Application]::DoEvents()

                    # Download
                    $dlOk = Download-StoreFile -Url $cUrl -Dest $cDest -Lvi $lvi
                    if (-not $dlOk) { continue }
                    $szMB=[Math]::Round((Get-Item $cDest).Length/1MB,1); $lvi.SubItems[2].Text="$szMB MB"
                    $lvi.SubItems[3].Text = T 'StatusReadingManifest'; [System.Windows.Forms.Application]::DoEvents()

                    # Pre-install build check
                    $pkgMinBuild = Get-PackageMinOSBuild -FilePath $cDest
                    if ($pkgMinBuild -gt 0 -and $pkgMinBuild -gt $currentBuild) {
                        $lvi.SubItems[3].Text = (T 'StatusIncompatTrying') + " (v$cVer build $pkgMinBuild)"
                        [System.Windows.Forms.Application]::DoEvents()
                        Remove-Item $cDest -Force -ErrorAction SilentlyContinue
                        # If no more candidates in queue, search other rings
                        if ($candidateQueue.Count -eq 0 -and -not $ringSearchDone) {
                            $ringSearchDone = $true
                            $lvi.SubItems[3].Text = T 'StatusIncompatRingSearch'
                            [System.Windows.Forms.Application]::DoEvents()
                            foreach ($altRing in $otherRings) {
                                try {
                                    $altHtml = Get-StorePackages -url $pfn -type "PackageFamilyName" -ring $altRing
                                    $altCandidates = Get-MainCandidatesFromHtml -Html $altHtml -Arch $selectedArch
                                    foreach ($ac in $altCandidates) {
                                        # Only add if version not already tried
                                        $alreadyTried = $false
                                        foreach ($tc in $allMainCandidates) { if ($tc.Version -eq $ac.Version) { $alreadyTried = $true; break } }
                                        if (-not $alreadyTried) {
                                            [void]$candidateQueue.Add($ac)
                                            [void]$allMainCandidates.Add($ac)
                                            # Also grab deps from this ring
                                            $altDeps = Get-DepPackagesFromHtml -Html $altHtml -Arch $selectedArch
                                            foreach ($key in $altDeps.Keys) {
                                                if (-not $currentDepPkgs.ContainsKey($key)) { $currentDepPkgs[$key] = $altDeps[$key] }
                                                else { $currentDepPkgs[$key] = @($currentDepPkgs[$key]) + @($altDeps[$key]) }
                                            }
                                        }
                                    }
                                } catch {}
                            }
                        }
                        continue
                    }

                    # Read manifest for deps
                    $requiredDeps=@()
                    try {
                        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
                        $zip=[System.IO.Compression.ZipFile]::OpenRead($cDest)
                        $mEntry=$zip.Entries | Where-Object {
                            $_.FullName -eq 'AppxBundleManifest.xml' -or
                            $_.FullName -eq 'AppxMetadata/AppxBundleManifest.xml' -or
                            $_.FullName -eq 'AppxManifest.xml'
                        } | Select-Object -First 1
                        if ($mEntry) {
                            $rdr=New-Object System.IO.StreamReader($mEntry.Open())
                            $xml=[xml]$rdr.ReadToEnd(); $rdr.Close()
                            $depNodes=$xml.SelectNodes("//*[local-name()='PackageDependency']")
                            foreach ($dn in $depNodes) {
                                $dName=$dn.GetAttribute("Name"); $dMinV=$dn.GetAttribute("MinVersion")
                                if ($dName -and $dMinV) {
                                    try { $requiredDeps+=[PSCustomObject]@{ Name=$dName; MinVersion=[Version]$dMinV } } catch {}
                                }
                            }
                        }
                        $zip.Dispose()
                    } catch {}

                    # Download deps
                    $depPaths=@(); $depDownloads=@()
                    if ($requiredDeps.Count -gt 0) {
                        foreach ($rd in $requiredDeps) {
                            $dCands=@()
                            foreach ($pkgName in $currentDepPkgs.Keys) {
                                if ($pkgName -like "$($rd.Name)*") {
                                    foreach ($dc in $currentDepPkgs[$pkgName]) {
                                        if ($dc.Version -ge $rd.MinVersion) { $dCands+=$dc }
                                    }
                                }
                            }
                            if ($dCands.Count -eq 0) { continue }
                            $best=$dCands | Sort-Object @{E={$archPriority[$_.Arch]}},@{E={$_.Version}} -Descending | Select-Object -First 1
                            $ddest=Join-Path $appFolder $best.FileName
                            $lvi.SubItems[3].Text="Dep: $($best.FileName)"; [System.Windows.Forms.Application]::DoEvents()
                            $ok=Download-StoreFile -Url $best.Url -Dest $ddest -Lvi $null
                            if ($ok) { $depPaths+=$ddest; $depDownloads+=[PSCustomObject]@{ Path=$ddest; Name=$rd.Name } }
                        }
                    } else {
                        foreach ($pkgName in ($currentDepPkgs.Keys | Where-Object { $_ -match 'VCLibs|UI\.Xaml|NET\.Native|WinJS' })) {
                            $best=$currentDepPkgs[$pkgName] | Sort-Object @{E={$archPriority[$_.Arch]}},@{E={$_.Version}} -Descending | Select-Object -First 1
                            if (-not $best) { continue }
                            $ddest=Join-Path $appFolder $best.FileName
                            $lvi.SubItems[3].Text="Dep: $($best.FileName)"; [System.Windows.Forms.Application]::DoEvents()
                            $ok=Download-StoreFile -Url $best.Url -Dest $ddest -Lvi $null
                            if ($ok) { $depPaths+=$ddest; $depDownloads+=[PSCustomObject]@{ Path=$ddest; Name=$pkgName } }
                        }
                    }

                    # Install deps
                    $orderedDeps=@(
                        ($depDownloads | Where-Object { $_.Name -match 'VCLibs' })
                        ($depDownloads | Where-Object { $_.Name -match 'NET.Native.Framework' })
                        ($depDownloads | Where-Object { $_.Name -match 'NET.Native.Runtime' })
                        ($depDownloads | Where-Object { $_.Name -notmatch 'VCLibs|NET.Native' })
                    )
                    foreach ($d in $orderedDeps) {
                        if (-not $d) { continue }
                        $lvi.SubItems[3].Text="Dep: $([System.IO.Path]::GetFileName($d.Path))"; [System.Windows.Forms.Application]::DoEvents()
                        try { Add-AppxProvisionedPackage -Online -PackagePath $d.Path -SkipLicense -ErrorAction Stop | Out-Null } catch {
                            try {
                                $dp=@{ Path=$d.Path; ErrorAction='Stop'; ForceUpdateFromAnyVersion=$true }
                                $c2=Get-Command Add-AppxPackage -ErrorAction SilentlyContinue
                                if ($c2 -and $c2.Parameters.ContainsKey('AllUsers')) { $dp['AllUsers']=$true }
                                Add-AppxPackage @dp
                            } catch {}
                        }
                    }

                    # ── INSTALL ──
                    $lvi.SubItems[3].Text="Installing..."; [System.Windows.Forms.Application]::DoEvents()
                    $installed=$false; $installError=""; $isIncompatError=$false

                    # Check if this package needs elevated (TrustedInstaller) install
                    $needsElevation = Test-PackageNeedsElevation -FilePath $cDest
                    if ($needsElevation) {
                        $lvi.SubItems[3].Text="[...] Elevated install (restricted capabilities)..."; [System.Windows.Forms.Application]::DoEvents()
                    }

                    if ($updateAllUsers) {
                        if ($needsElevation) {
                            # Go straight to TrustedInstaller for packages with restricted capabilities
                            $tiCmd2 = "Add-AppxProvisionedPackage -Online -PackagePath '$cDest' -SkipLicense"
                            if ($depPaths.Count -gt 0) {
                                $depArg = ($depPaths | ForEach-Object { "'$_'" }) -join ','
                                $tiCmd2 = "Add-AppxProvisionedPackage -Online -PackagePath '$cDest' -SkipLicense -DependencyPackagePath @($depArg)"
                            }
                            $lvi.SubItems[3].Text="[...] TrustedInstaller kurulum deneniyor..."; [System.Windows.Forms.Application]::DoEvents()
                            $tiOk2 = Invoke-AsTrustedInstaller -Command $tiCmd2
                            if ($tiOk2) {
                                $lvi.SubItems[3].Text="$(T 'TagOk') $(T 'StatusOkTI') (v$cVer)"; $lvi.BackColor=[System.Drawing.Color]::FromArgb(235,255,235); $successCount++; $installed=$true
                            } else {
                                # TI failed — try Add-AppxPackage AllUsers as fallback
                                try {
                                    $apparamsE=@{ Path=$cDest; ErrorAction='Stop'; ForceApplicationShutdown=$true; ForceUpdateFromAnyVersion=$true }
                                    if ($depPaths.Count -gt 0) { $apparamsE['DependencyPath']=$depPaths }
                                    $cmdInfoE=Get-Command Add-AppxPackage -ErrorAction SilentlyContinue
                                    if ($cmdInfoE -and $cmdInfoE.Parameters.ContainsKey('AllUsers')) { $apparamsE['AllUsers']=$true }
                                    Add-AppxPackage @apparamsE
                                    $lvi.SubItems[3].Text="$(T 'TagOk') $(T 'DlgInstallAllUsers') (v$cVer)"; $lvi.BackColor=[System.Drawing.Color]::FromArgb(235,255,235); $successCount++; $installed=$true
                                } catch {
                                    $installError=$_.Exception.Message; $isIncompatError = Test-BuildIncompatError $installError
                                }
                            }
                        } else {
                            try {
                                $pparams=@{ Online=$true; PackagePath=$cDest; SkipLicense=$true; ErrorAction='Stop' }
                                if ($depPaths.Count -gt 0) { $pparams['DependencyPackagePath']=$depPaths }
                                Add-AppxProvisionedPackage @pparams | Out-Null
                                $lvi.SubItems[3].Text="$(T 'TagOk') $(T 'StatusOkAllUsers') (v$cVer)"; $lvi.BackColor = [System.Drawing.Color]::FromArgb(235, 255, 235); $successCount++; $installed=$true
                            } catch {
                                $hr='{0:X8}' -f $_.Exception.HResult
                                if ($hr -match '80073CF9') { $lvi.SubItems[3].Text="$(T 'TagOk') $((T 'StatusOkAlready') -f $cVer)"; $lvi.BackColor=[System.Drawing.Color]::FromArgb(235,255,235); $successCount++; $installed=$true }
                                elseif ($hr -match '80070005') {
                                    $lvi.SubItems[3].Text="[...] TrustedInstaller yoluyla deneniyor..."; [System.Windows.Forms.Application]::DoEvents()
                                    $tiCmd2 = "Add-AppxProvisionedPackage -Online -PackagePath '$cDest' -SkipLicense"
                                    $tiOk2 = Invoke-AsTrustedInstaller -Command $tiCmd2
                                    if ($tiOk2) { $lvi.SubItems[3].Text="$(T 'TagOk') $(T 'StatusOkTI') (v$cVer)"; $lvi.BackColor=[System.Drawing.Color]::FromArgb(235,255,235); $successCount++; $installed=$true }
                                    else { $lvi.SubItems[3].Text="$(T 'TagSkip') $(T 'StatusSkipAccess')"; $skippedCount++; $installed=$true }
                                }
                                else { $installError=$_.Exception.Message; $isIncompatError = Test-BuildIncompatError $installError }
                            }
                        }
                    }
                    if (-not $installed -and -not $isIncompatError) {
                        try {
                            $apparams=@{ Path=$cDest; ErrorAction='Stop'; ForceApplicationShutdown=$true; ForceUpdateFromAnyVersion=$true }
                            if ($depPaths.Count -gt 0) { $apparams['DependencyPath']=$depPaths }
                            if ($updateAllUsers) {
                                $cmdInfo=Get-Command Add-AppxPackage -ErrorAction SilentlyContinue
                                if ($cmdInfo -and $cmdInfo.Parameters.ContainsKey('AllUsers')) { $apparams['AllUsers']=$true }
                            }
                            Add-AppxPackage @apparams
                            $mt = if ($updateAllUsers) { T 'DlgInstallAllUsers' } else { T 'DlgInstallCurrentUser' }
                            $lvi.SubItems[3].Text="$(T 'TagOk') $mt (v$cVer)"; $lvi.BackColor = [System.Drawing.Color]::FromArgb(235, 255, 235); $successCount++; $installed=$true
                        } catch {
                            $hr='{0:X8}' -f $_.Exception.HResult
                            if ($hr -match '80073CF9') { $lvi.SubItems[3].Text="$(T 'TagOk') $((T 'StatusOkAlready') -f $cVer)"; $lvi.BackColor=[System.Drawing.Color]::FromArgb(235,255,235); $successCount++; $installed=$true }
                            elseif ($hr -match '80070005') { $lvi.SubItems[3].Text="$(T 'TagSkip') $(T 'StatusSkipSystem') (0x80070005)"; $skippedCount++; $installed=$true }
                            else { $installError=$_.Exception.Message; $isIncompatError = Test-BuildIncompatError $installError }
                        }
                    }
                    if (-not $installed -and -not $isIncompatError) {
                        try {
                            $apparams=@{ Path=$cDest; ErrorAction='Stop'; ForceApplicationShutdown=$true }
                            if ($depPaths.Count -gt 0) { $apparams['DependencyPath']=$depPaths }
                            Add-AppxPackage @apparams
                            $lvi.SubItems[3].Text="[OK] Updated current user (v$cVer)"; $lvi.BackColor = [System.Drawing.Color]::FromArgb(235, 255, 235); $successCount++; $installed=$true
                        } catch { $installError=$_.Exception.Message; $isIncompatError = Test-BuildIncompatError $installError }
                    }
                    # If still not installed and not an incompat error, show the real error immediately
                    if (-not $installed -and -not $isIncompatError -and $installError) {
                        $lvi.SubItems[3].Text = Resolve-AppxError -ErrorMessage $installError -PackagePath $cDest
                        $lvi.BackColor = [System.Drawing.Color]::FromArgb(255,235,235)
                        $failedCount++; $finalInstalled = $true; break
                    }

                    if ($installed) { $finalInstalled = $true; break }

                    if ($isIncompatError) {
                        $lvi.SubItems[3].Text = (T 'StatusIncompatTrying') + " (v$cVer)"
                        [System.Windows.Forms.Application]::DoEvents()
                        Remove-Item $cDest -Force -ErrorAction SilentlyContinue
                        # Search other rings if queue empty
                        if ($candidateQueue.Count -eq 0 -and -not $ringSearchDone) {
                            $ringSearchDone = $true
                            $lvi.SubItems[3].Text = T 'StatusIncompatRingSearch'; [System.Windows.Forms.Application]::DoEvents()
                            foreach ($altRing in $otherRings) {
                                try {
                                    $altHtml = Get-StorePackages -url $pfn -type "PackageFamilyName" -ring $altRing
                                    $altCands = Get-MainCandidatesFromHtml -Html $altHtml -Arch $selectedArch
                                    foreach ($ac in $altCands) {
                                        $dup = $false; foreach ($tc in $allMainCandidates) { if ($tc.Version -eq $ac.Version) { $dup=$true; break } }
                                        if (-not $dup) {
                                            [void]$candidateQueue.Add($ac); [void]$allMainCandidates.Add($ac)
                                            $altDeps = Get-DepPackagesFromHtml -Html $altHtml -Arch $selectedArch
                                            foreach ($key in $altDeps.Keys) {
                                                if (-not $currentDepPkgs.ContainsKey($key)) { $currentDepPkgs[$key]=$altDeps[$key] }
                                                else { $currentDepPkgs[$key] = @($currentDepPkgs[$key]) + @($altDeps[$key]) }
                                            }
                                        }
                                    }
                                } catch {}
                            }
                        }
                        continue
                    }

                    # Non-incompat error — final fail
                    $lvi.SubItems[3].Text = Resolve-AppxError -ErrorMessage $installError -PackagePath $cDest
                    $failedCount++; $finalInstalled = $true; break
                }

                if (-not $finalInstalled) {
                    if (-not $lvi) {
                        $lvi=New-Object System.Windows.Forms.ListViewItem($appName)
                        $lvi.SubItems.Add($curVerStr); $lvi.SubItems.Add("-"); $lvi.SubItems.Add("")
                        $listView.Items.Add($lvi) | Out-Null
                    }
                    $lvi.SubItems[3].Text = "[FAIL] " + (T 'StatusIncompatNoCompat') + " (build: $currentBuild)"
                    $lvi.BackColor = [System.Drawing.Color]::FromArgb(255,235,235)
                    $failedCount++
                }
            } catch {
                $errMsg = $_.Exception.Message
                # Shorten but keep informative
                $errShort = if ($errMsg.Length -gt 120) { $errMsg.Substring(0,120) + "..." } else { $errMsg }
                $lv2=New-Object System.Windows.Forms.ListViewItem($appName)
                $lv2.SubItems.Add($curVerStr); $lv2.SubItems.Add("-")
                $lv2.SubItems.Add("[FAIL] $errShort")
                $lv2.BackColor = [System.Drawing.Color]::FromArgb(255,235,235)
                $listView.Items.Add($lv2) | Out-Null; $failedCount++
            }
        }

        $statusLabel.Text = (T 'StatusUpdateDone') -f $successCount, $skippedCount, $failedCount
        $progressBar.Value=100

        Set-UIBusy $false
        $downloadButton.Enabled = $false     # No fetch done, nothing to download
        $installAppsButton.Enabled = $false  # These are update-result rows, not installable files

        $updateSummary = (T 'StatusUpdateDone') -f $successCount, $skippedCount, $failedCount
        $resType = if ($failedCount -gt 0) { 'Warning' } else { 'Success' }
        Show-InfoDialog -Message $updateSummary -Title (T 'InstallResultTitle') -Type $resType -OkText (T 'MsgOk')
    } catch {
        Set-UIBusy $false
        Show-Toast -Message $_.Exception.Message -Type "Error"
        $statusLabel.Text = T 'StatusErrorOccurred'
    }
})

# Layout helper - used by both Load and Resize (COMPACT LAYOUT)
function Update-MainFormLayout {
    $fWidth  = [int]$form.ClientSize.Width
    $fHeight = [int]$form.ClientSize.Height
    $pad     = 10    # outer padding
    $gap     = 6     # gap between adjacent controls
    $cw      = [int]($fWidth - $pad * 2)  # content width

    # ─── Top-right: Lang (42px) + Info (24px) buttons ──────────────────
    $infoW = 24; $langW = 42
    $langButton.SetBounds(($fWidth - $pad - $infoW - $gap - $langW), 10, $langW, 22)
    $infoButton.SetBounds(($fWidth - $pad - $infoW), 10, $infoW, 22)

    # ─── Row 1 (y=10, h=25): Package ComboBox (stretches, minus lang/info) ──
    $row1Right = $fWidth - $pad - $infoW - $gap - $langW - $gap
    $packageCombo.SetBounds($pad, 10, ($row1Right - $pad), 25)

    # ─── Row 2 (y=42, h=25): URL/Product ID TextBox + Type dropdown ─────
    $typeComboW = 140
    $productIdTextBox.SetBounds($pad, 42, ($cw - $typeComboW - $gap), 25)
    $inputTypeCombo.SetBounds(($pad + $cw - $typeComboW), 42, $typeComboW, 25)

    # ─── Row 3 (y=76, h=26): Fetch | CheckInstalled | ... | Arch:[cb] | Ring:[cb] ──
    # Right side (arch+ring) is fixed width, left side (fetch+installed) stretches
    $archLabelW = 38; $archComboW = 90
    $ringLabelW = 38; $ringComboW = 90
    $rightBlockW = $archLabelW + $archComboW + $gap + $ringLabelW + $ringComboW
    $rightBlockX = $fWidth - $pad - $rightBlockW
    # Left buttons: Fetch takes ~55%, CheckInstalled ~45% of remaining space
    $leftSpace = $rightBlockX - $pad - $gap  # width available for the two buttons
    $fetchW = [int]([Math]::Max(140, $leftSpace * 0.54))
    $instW  = $leftSpace - $fetchW - $gap
    if ($instW -lt 120) { $instW = 120; $fetchW = $leftSpace - $instW - $gap }
    $fetchButton.SetBounds($pad, 76, $fetchW, 26)
    $installedAppsButton.SetBounds(($pad + $fetchW + $gap), 76, $instW, 26)
    # Arch/Ring block (anchored right)
    $ax = $rightBlockX
    $archLabel.SetBounds($ax, 79, $archLabelW, 20); $ax += $archLabelW
    $archCombo.SetBounds($ax, 77, $archComboW, 25); $ax += $archComboW + $gap
    $ringLabel.SetBounds($ax, 79, $ringLabelW, 20); $ax += $ringLabelW
    $ringCombo.SetBounds($ax, 77, $ringComboW, 25)

    # ─── Bottom controls (from bottom up) ──────────────────────────────
    $btnH       = 30
    $actionY    = [int]($fHeight - $pad - $btnH)              # main actions row
    $statusY    = [int]($actionY - 2 - 18)                    # status label
    $progY      = [int]($statusY - 2 - 14)                    # progress bar (14px thin)
    $selRowY    = [int]($progY - 6 - 24)                      # select/deselect/reset row

    # Select All / Deselect All / (spacer) / Reset — single compact row
    # Reset width is dynamic (set by Update-ResetButtonWidth based on its current text);
    # keep whatever width it currently has and only re-anchor it to the right edge.
    $smallBtnW = 115
    $deselectBtnW = 135
    $selectAllButton.SetBounds($pad, $selRowY, $smallBtnW, 24)
    $deselectAllButton.SetBounds(($pad + $smallBtnW + $gap), $selRowY, $deselectBtnW, 24)
    $curResetW = if ($resetButton.Width -ge 90) { $resetButton.Width } else { 90 }
    $resetButton.SetBounds(($fWidth - $pad - $curResetW), $selRowY, $curResetW, 24)

    # Progress bar (thin, full width)
    $progressBar.SetBounds($pad, $progY, $cw, 14)
    # Status label
    $statusLabel.SetBounds($pad, $statusY, $cw, 18)

    # Main action buttons — 3 equal-width buttons in one row
    $third = [int](($cw - $gap * 2) / 3)
    $downloadButton.SetBounds($pad, $actionY, $third, $btnH)
    $installAppsButton.SetBounds(($pad + $third + $gap), $actionY, $third, $btnH)
    $installButton.SetBounds(($pad + ($third + $gap) * 2), $actionY, ($cw - ($third + $gap) * 2), $btnH)

    # ─── ListView fills the middle space ───────────────────────────────
    $lvTop    = 112                                           # below row 3
    $lvBottom = $selRowY - 8
    $lvW = $cw
    $listView.SetBounds($pad, $lvTop, $lvW, [Math]::Max(80, $lvBottom - $lvTop))

    # Auto-fill column 0 (Package) for main window
    $fixedMainW = $listView.Columns[1].Width + $listView.Columns[2].Width + $listView.Columns[3].Width
    $remainMainW = $listView.ClientSize.Width - $fixedMainW - 4
    if ($remainMainW -gt 150) { $listView.Columns[0].Width = $remainMainW }
    else { $listView.Columns[0].Width = 290 }

    $listView.Columns[3].Width = -2
}

# Auto-resize on load and resize
$form.Add_Load({ Update-MainFormLayout; Apply-Lang })
$form.Add_Resize({ Update-MainFormLayout })

# Show form
$form.ShowDialog()