VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebDriverManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Description = "This class is used to maintain Selenium driver/browser version alignment"
'@ModuleDescription "This class is used to maintain Selenium driver/browser version alignment"
'@Exposed
'@folder("SeleniumVBA.Source")
' ==========================================================================
' SeleniumVBA v7.5
'
' A Selenium wrapper for browser automation developed for MS Office VBA
'
' https://github.com/GCuser99/SeleniumVBA/tree/main
'
' Contact Info:
'
' https://github.com/6DiegoDiego9
' https://github.com/GCUser99
' ==========================================================================
' MIT License
'
' Copyright (c) 2023-2026, GCUser99 and 6DiegoDiego9 (https://github.com/GCuser99/SeleniumVBA)
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in all
' copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
' SOFTWARE.
' ==========================================================================
'
' DESCRIPTION:
'
'    This class was written for use in Selenium VBA projects to manage webdriver-browser
'    version compatibility.
'
' USAGE:
'
'    Dim mngr As New WebDriverManager
'
'    Debug.Print mngr.AlignEdgeDriverWithBrowser()
'    Debug.Print mngr.AlignChromeDriverWithBrowser()
'    Debug.Print mngr.AlignFirefoxDriverWithBrowser()
'
'    Alternatively, the update process can be controlled with more granularity, as in the following perturbation...
'
'    Dim mngr As New WebDriverManager
'    driverPath = ".\chromedriver.exe"
'    bverInstalled = mngr.GetInstalledBrowserVersion(svbaBrowser.Chrome)
'    dverInstalled = mngr.GetInstalledDriverVersion(svbaBrowser.Chrome, driverPath)
'    If mngr.CheckCompatibilityLevel(bverInstalled, dverInstalled) < svbaExactMatch Then
'        resp = MsgBox("There is a more compatible driver available - would you like to install?", vbYesNo)
'        If resp = vbYes Then
'            dverCompat = mngr.GetCompatibleDriverVersion(svbaBrowser.Chrome, bverInstalled)
'            mngr.DownloadAndInstallDriver svbaBrowser.Chrome, dverCompat, driverPath
'        End If
'    End If
'
' NOTES:
'
'   If the driver has not yet been installed, the Align* methods will detect that and install
'   The Align* methods have a runSilent input parameter that if set to True, will not throw any of the expected errors -
'   this is used with the auto-check/install of the WebDriver Start* methods to make this feature as innocuous/stealth as possible.
'   Relative driver paths are supported (e.g. ".\msedgedriver.exe").
'   Use the DefaultDriverFolder property or the SeleniumVBA.ini file to specify a driver location other than the Downloads dir
'   A different level of minimum version compatibility can be specified [svbaMajor, svbaMinor, svbaBuildMajor, svbaExactMatch].
'   The default level is set for the Align* methods to svbaExactMatch, meaning that the most recent compatible release
'   will be installed if it is not already. However, as an example, the setting for the auto-check in the Start method of
'   the WebDriver class is to a level of svbaBuildMajor, meaning that only if there is a newer compatible driver with a different
'   build major version will the install occur, with the intent to reduce the number of requests to the driver servers.
'
' REFERENCES:
'
'   Windows Script Host Model
'   Microsoft Shell Controls and Automation
'   Microsoft XML, V6.0
'   Microsoft WMI Scripting V1.2 Library
'
Option Explicit

Private Declare PtrSafe Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, ByVal dwFlags As Long) As Long

Private mDefaultDriverFolder As String

Private Const verBrowserNotFound As String = "-99.0.000.00"
Private Const verDriverNotFound As String = "000.0.000.00"

Public Enum svbaCompatibility
    svbaNotCompatible = 0
    svbaMajor = 1
    svbaMinor = 2
    svbaBuildMajor = 3
    svbaExactMatch = 4
End Enum

Public Enum svbaBrowser
    Chrome = 1
    Edge = 2
    Firefox = 3
End Enum

Public Enum svbaPlatform
    svbaSystem = 0
    svbaWin32 = 1
    svbaWin64 = 2
End Enum

Public Enum svbaChannel
    svbaStable = 0
    svbaBeta = 1
    svbaDev = 2
    svbaCanary = 3
End Enum

Private Sub Class_Initialize()
    Dim oShell As Shell32.Shell: Set oShell = New Shell32.Shell
    Dim iniFilePath As String

    'attempt to read global variable values from optional settings file - if not successful,
    'then assign a system default value (last input parameter of ReadIniFileEntry)
    iniFilePath = getFullLocalPath(thisLibFolderPath, , True) & "\SeleniumVBA.ini"
    Me.DefaultDriverFolder = readIniFileEntry(iniFilePath, "GENERAL", "driver_location_folder", oShell.Namespace("shell:Downloads").Self.Path)
End Sub

'@Description("Sets the default driver folder path")
Public Property Let DefaultDriverFolder(ByVal folderPath As String)
Attribute DefaultDriverFolder.VB_Description = "Sets the default driver folder path"
    mDefaultDriverFolder = WebShared.getFullLocalPath(folderPath, , True)
End Property
Public Property Get DefaultDriverFolder() As String
    DefaultDriverFolder = mDefaultDriverFolder
End Property

Friend Function AlignDriverWithBrowser(ByVal browser As svbaBrowser, ByVal driverPath As String, Optional ByVal minCompatibilityLevel As svbaCompatibility = svbaExactMatch, Optional ByVal runSilent As Boolean = False, Optional ByVal platform As svbaPlatform = svbaSystem, Optional ByVal browserPath As String = vbNullString) As String
    Dim bverInstalled As String
    Dim dverCompat As String
    Dim respStr As String
    Dim dverInstalled As String
    Dim fullDriverPath As String
    Dim fxMajor As String
    Dim cachedMajor As String, cachedDriver As String, cachedOn As Date
    Const cacheMaxAgeDays As Long = 7
    Dim errNum As Long, errSrc As String, errDesc As String

    'any runtime error below (download, extraction, file copy, WMI, Exec...) ends up in the handler,
    'which honors runSilent - so the auto-check in WebDriver.Start can never break the user's script
    On Error GoTo failed

    'get the installed versions of driver and browser
    bverInstalled = GetInstalledBrowserVersion(browser, browserPath)

    'user might be using a portable browser that will be set in capabilities
    'so if browser is not found in registry, then set browser version to a
    'dummy value and then install latest driver, if not already installed
    If Left$(bverInstalled, 5) = "Error" Then bverInstalled = verBrowserNotFound

    dverInstalled = GetInstalledDriverVersion(browser, driverPath)

    Select Case browser
    Case svbaBrowser.Edge, svbaBrowser.Chrome
        'because of the way Edge and Chrome maintain synchrony between driver and browser version numbers
        'we can compare installed driver and installed browser version strings to determine compatibility
        'without having to make a url request - only if they are incompatible do we need to make the request
        If CheckCompatibilityLevel(bverInstalled, dverInstalled) < minCompatibilityLevel Then
            'the installed driver version is sufficiently different than the installed browser version
            'so find the most compatible driver version for installed browser
            If bverInstalled = verBrowserNotFound Then
                'browser not detected: "latest" is only a guess. The automatic check must not replace a driver
                'that exists - it may be the right one for a browser we failed to detect (or one behind the
                'latest stable release). Explicit calls (svbaExactMatch) still update.
                If dverInstalled <> verDriverNotFound And minCompatibilityLevel < svbaExactMatch Then
                    AlignDriverWithBrowser = getBrowserString(browser) & " Browser not detected - existing Webdriver left in place." & _
                        vbNewLine & vbNewLine & "Browser version: Not found" & vbNewLine & "Driver version:    " & dverInstalled
                    Exit Function
                End If
                dverCompat = GetLatestDriverVersion(browser)
            Else
                dverCompat = GetCompatibleDriverVersion(browser, bverInstalled)
            End If
    
            'check if we have an error and then take appropriate action
            If dverCompat Like "Error*" Then
                If runSilent Then 'don't throw the error - just report back to caller
                    AlignDriverWithBrowser = dverCompat
                    Exit Function
                Else
                    Err.Raise 1, "WebDriverManager", dverCompat
                End If
            End If
        
            'dverCompat is a validated same-major version (or the latest, if no browser was found);
            'only install if it differs enough from what's installed.
            If CheckCompatibilityLevel(dverCompat, dverInstalled) < minCompatibilityLevel Then
                Debug.Print Now, getBrowserString(browser), "browser=" & bverInstalled, "driver=" & dverInstalled, "installing=" & dverCompat
                DownloadAndInstallDriver browser, dverCompat, driverPath, platform
                dverInstalled = dverCompat
                respStr = "The latest " & getBrowserString(browser) & " Webdriver was installed."
            Else
                respStr = getBrowserString(browser) & " Webdriver and Browser are compatible."
            End If
        Else
            respStr = getBrowserString(browser) & " Webdriver and Browser are compatible."
        End If
    Case svbaBrowser.Firefox
        fullDriverPath = WebShared.getFullLocalPath(driverPath, mDefaultDriverFolder, False)
        fxMajor = selectVersionPart(bverInstalled, 1)

        'fast path: nothing relevant has changed since the last successful check - skip the network
        If minCompatibilityLevel < svbaExactMatch And bverInstalled <> verBrowserNotFound Then
            If readDriverCache(fullDriverPath, cachedMajor, cachedDriver, cachedOn) Then
                ' cache format looks like: 146|0.37.1|46347
                If cachedMajor = fxMajor And cachedDriver = dverInstalled And (Date - cachedOn) >= 0 And (Date - cachedOn) < cacheMaxAgeDays Then
                    AlignDriverWithBrowser = "Firefox Webdriver and Browser are compatible." & vbNewLine & vbNewLine & _
                        "Browser version: " & bverInstalled & vbNewLine & "Driver version:    " & dverInstalled
                    Exit Function
                End If
            End If
        End If
        
        'get the compatible driver version for the installed browser
        If bverInstalled = verBrowserNotFound Then
            dverCompat = GetLatestDriverVersion(browser)
        Else
            dverCompat = GetCompatibleDriverVersion(browser, bverInstalled)
        End If
             
        'check if we have an error and then take appropriate action
        If dverCompat Like "Error*" Then
            If runSilent Then 'don't throw the error - just report back to caller
                AlignDriverWithBrowser = dverCompat
                Exit Function
            Else
                Err.Raise 1, "WebDriverManager", dverCompat
            End If
        End If
    
        If CheckCompatibilityLevel(dverCompat, dverInstalled) < minCompatibilityLevel Then
            'the installed driver version is sufficiently different than the installed browser version
            'so install it
            DownloadAndInstallDriver browser, dverCompat, driverPath, platform
            dverInstalled = dverCompat
            respStr = "The latest " & getBrowserString(browser) & " Webdriver was installed."
        Else
            respStr = getBrowserString(browser) & " Webdriver and Browser are compatible."
        End If
        
        'record the successful outcome (only reached when no error was returned/raised above)
        If bverInstalled <> verBrowserNotFound Then writeDriverCache fullDriverPath, fxMajor, dverInstalled
    End Select

    If bverInstalled = verBrowserNotFound Then bverInstalled = "Not found"

    respStr = respStr & vbNewLine & vbNewLine & "Browser version: " & bverInstalled & vbNewLine & "Driver version:    " & dverInstalled

    AlignDriverWithBrowser = respStr
    Exit Function

failed:
    errNum = Err.Number: errSrc = Err.Source: errDesc = Err.Description
    If runSilent Then
        If Left$(errDesc, 5) = "Error" Then
            AlignDriverWithBrowser = errDesc
        Else
            AlignDriverWithBrowser = "Error: " & errDesc
        End If
    Else
        Err.Raise errNum, errSrc, errDesc   'raised from inside the handler, so it goes to the caller
    End If
End Function

'@Description("Checks if driver is installed, or if installed driver is compatibile with installed browser, and then installs an updated driver if needed. Pass browserPath for a portable/non-default browser")
Public Function AlignEdgeDriverWithBrowser(Optional ByVal driverPath As String = "msedgedriver.exe", Optional ByVal minCompatibilityLevel As svbaCompatibility = svbaExactMatch, Optional ByVal runSilent As Boolean = False, Optional ByVal platform As svbaPlatform = svbaSystem, Optional ByVal browserPath As String = vbNullString) As String
Attribute AlignEdgeDriverWithBrowser.VB_Description = "Checks if driver is installed, or if installed driver is compatibile with installed browser, and then installs an updated driver if needed. Pass browserPath for a portable/non-default browser"
    AlignEdgeDriverWithBrowser = AlignDriverWithBrowser(svbaBrowser.Edge, driverPath, minCompatibilityLevel, runSilent, platform, browserPath)
End Function

'@Description("Checks if driver is installed, or if installed driver is compatibile with installed browser, and then installs an updated driver if needed. Pass browserPath for a portable/non-default browser")
Public Function AlignChromeDriverWithBrowser(Optional ByVal driverPath As String = "chromedriver.exe", Optional ByVal minCompatibilityLevel As svbaCompatibility = svbaExactMatch, Optional ByVal runSilent As Boolean = False, Optional ByVal platform As svbaPlatform = svbaSystem, Optional ByVal browserPath As String = vbNullString) As String
Attribute AlignChromeDriverWithBrowser.VB_Description = "Checks if driver is installed, or if installed driver is compatibile with installed browser, and then installs an updated driver if needed. Pass browserPath for a portable/non-default browser"
    AlignChromeDriverWithBrowser = AlignDriverWithBrowser(svbaBrowser.Chrome, driverPath, minCompatibilityLevel, runSilent, platform, browserPath)
End Function

'@Description("Checks if driver is installed, or if installed driver is compatibile with installed browser, and then installs an updated driver if needed. Pass browserPath for a portable/non-default browser")
Public Function AlignFirefoxDriverWithBrowser(Optional ByVal driverPath As String = "geckodriver.exe", Optional ByVal minCompatibilityLevel As svbaCompatibility = svbaExactMatch, Optional ByVal runSilent As Boolean = False, Optional ByVal platform As svbaPlatform = svbaSystem, Optional ByVal browserPath As String = vbNullString) As String
Attribute AlignFirefoxDriverWithBrowser.VB_Description = "Checks if driver is installed, or if installed driver is compatibile with installed browser, and then installs an updated driver if needed. Pass browserPath for a portable/non-default browser"
    AlignFirefoxDriverWithBrowser = AlignDriverWithBrowser(svbaBrowser.Firefox, driverPath, minCompatibilityLevel, runSilent, platform, browserPath)
End Function

'@Description("Returns the installed Driver version")
Public Function GetInstalledDriverVersion(ByVal browser As svbaBrowser, Optional ByVal driverPath As Variant) As String
Attribute GetInstalledDriverVersion.VB_Description = "Returns the installed Driver version"
    Dim wsh As IWshRuntimeLibrary.WshShell 'CreateObject("WScript.Shell")
    Dim fso As FileSystemObject
    Dim resp As Variant

    If IsMissing(driverPath) Then
        Select Case browser
        Case svbaBrowser.Chrome
            driverPath = ".\chromedriver.exe"
        Case svbaBrowser.Edge
            driverPath = ".\msedgedriver.exe"
        Case svbaBrowser.Firefox
            driverPath = ".\geckodriver.exe"
        End Select
    End If

    driverPath = WebShared.getFullLocalPath(driverPath, mDefaultDriverFolder, False)
    
    Set fso = New FileSystemObject
    If Not fso.FileExists(driverPath) Then
        GetInstalledDriverVersion = verDriverNotFound
        Exit Function
    End If
    
    If browser = svbaBrowser.Edge Or browser = svbaBrowser.Chrome Then
        'see if it can be found from embedded extended file properties first - much faster and less disruptive
        resp = findVersionInString(fso.GetFileVersion(driverPath), browser)
        If resp <> vbNullString Then
            GetInstalledDriverVersion = resp
            Exit Function
        End If
    End If

    resp = runHiddenCapture(driverPath, "--version")
    GetInstalledDriverVersion = findVersionInString(resp, browser)
End Function

'@Description("Returns the compatibility level between a pair of version strings")
Public Function CheckCompatibilityLevel(ByVal versionString1 As String, ByVal versionString2 As String) As svbaCompatibility
Attribute CheckCompatibilityLevel.VB_Description = "Returns the compatibility level between a pair of version strings"
    Dim vermajor1 As Variant, verminor1 As Variant, verbuildmajor1 As Variant, verbuildminor1 As Variant
    Dim vermajor2 As Variant, verminor2 As Variant, verbuildmajor2 As Variant, verbuildminor2 As Variant

    'a missing/unknown version on either side can never be compatible - say so explicitly
    'rather than relying on the sentinel values' major parts never matching a real version
    If isUnknownVersion(versionString1) Or isUnknownVersion(versionString2) Then
        CheckCompatibilityLevel = svbaNotCompatible
        Exit Function
    End If

    vermajor1 = selectVersionPart(versionString1, 1)
    verminor1 = selectVersionPart(versionString1, 2)
    verbuildmajor1 = selectVersionPart(versionString1, 3)
    If countVersionParts(versionString1) > 3 Then verbuildminor1 = selectVersionPart(versionString1, 4) Else verbuildminor1 = "0"

    vermajor2 = selectVersionPart(versionString2, 1)
    verminor2 = selectVersionPart(versionString2, 2)
    verbuildmajor2 = selectVersionPart(versionString2, 3)
    If countVersionParts(versionString2) > 3 Then verbuildminor2 = selectVersionPart(versionString2, 4) Else verbuildminor2 = "0"

    If vermajor1 <> vermajor2 Then
        CheckCompatibilityLevel = svbaNotCompatible
        Exit Function
    End If

    If verminor1 <> verminor2 Then
        CheckCompatibilityLevel = svbaMajor
        Exit Function
    End If

    If verbuildmajor1 <> verbuildmajor2 Then
        CheckCompatibilityLevel = svbaMinor
        Exit Function
    End If

    If verbuildminor1 <> verbuildminor2 Then
        CheckCompatibilityLevel = svbaBuildMajor
        Exit Function
    End If

    CheckCompatibilityLevel = svbaExactMatch
End Function

'@Description("Returns the latest Driver version")
Public Function GetLatestDriverVersion(ByVal browser As svbaBrowser, Optional ByVal channel As svbaChannel = svbaStable) As String
Attribute GetLatestDriverVersion.VB_Description = "Returns the latest Driver version"
    Dim Url As String
    Dim respTxt As Variant

    Select Case browser
    Case svbaBrowser.Edge
        Url = "https://msedgedriver.microsoft.com/LATEST_" & UCase$(getChannelString(channel)) 'STABLE, BETA, DEV, CANARY
        GetLatestDriverVersion = validateVersionResponse(requestData(Url), browser)
    Case svbaBrowser.Chrome
        Url = "https://googlechromelabs.github.io/chrome-for-testing/LATEST_RELEASE_" & UCase$(getChannelString(channel)) 'STABLE, BETA, DEV, CANARY
        GetLatestDriverVersion = validateVersionResponse(requestData(Url), browser)
    Case svbaBrowser.Firefox
        Url = "https://api.github.com/repos/mozilla/geckodriver/releases/latest"
        respTxt = requestData(Url)
        'pass network errors through rather than letting the parser mask them as "Release Not Found"
        If respTxt Like "Error*" Or respTxt = "Release Not Found" Then
            GetLatestDriverVersion = validateVersionResponse(respTxt, browser)
            Exit Function
        End If
        GetLatestDriverVersion = validateVersionResponse(findLatestFirefoxVersion(respTxt), browser)
    End Select
End Function

'@Description("Returns the most recent compatible Driver version given the installed Browser version")
Public Function GetCompatibleDriverVersion(ByVal browser As svbaBrowser, ByVal browserVersion As String) As String
Attribute GetCompatibleDriverVersion.VB_Description = "Returns the most recent compatible Driver version given the installed Browser version"
    Dim verMajor As String
    Dim browserBuild  As String
    Dim respTxt As Variant
    Dim Url As String
    Dim exactVer As String
    Dim result As Variant

    'This function, if called from WebDriver class as part of auto-updater, needs to execute as silently
    'as possible - errors are returned as "Error..." strings rather than raised.
    '
    'For Chrome and Edge the driver MAJOR version must equal the browser major version, so this function
    'never falls back to an older major - if no same-major driver is available it returns an error and
    'the caller leaves the currently installed driver in place.

    'for chrome info:
    'https://chromedriver.chromium.org/downloads/version-selection
    'https://github.com/GoogleChromeLabs/chrome-for-testing#json-api-endpoints

    'for edge info:
    'https://developer.microsoft.com/en-us/microsoft-edge/tools/webdriver/
    
    'Chrome/Edge: the browser version is used to build URLs and in numeric comparisons - make sure
    'it is a well-formed 4-part version first (guards against an odd registry fallback value)
    If browser = svbaBrowser.Chrome Or browser = svbaBrowser.Edge Then
        If Left$(validateVersionResponse(browserVersion, browser), 5) = "Error" Then
            GetCompatibleDriverVersion = "Error: Unrecognized " & getBrowserString(browser) & " version: " & browserVersion
            Exit Function
        End If
    End If
    
    Select Case browser
    Case svbaBrowser.Edge
        verMajor = selectVersionPart(browserVersion, 1)

        '1) latest driver release for the browser's major version
        Url = "https://msedgedriver.microsoft.com/LATEST_RELEASE_" & verMajor & "_WINDOWS"
        respTxt = requestData(Url)
        If respTxt Like "Error*" Then GetCompatibleDriverVersion = respTxt: Exit Function

        If respTxt <> "Release Not Found" Then
            GetCompatibleDriverVersion = validateCompatibleVersion(respTxt, browser, browserVersion)
            Exit Function
        End If

        '2) LATEST file not (yet) published for this major, e.g. on release day. Microsoft publishes a
        'driver for every Edge build, so check whether the exact-match driver package exists (HEAD only)
        exactVer = validateVersionResponse(browserVersion, browser)
        If Left$(exactVer, 5) = "Error" Then GetCompatibleDriverVersion = "Error: Release Not Found": Exit Function

        result = urlExists("https://msedgedriver.microsoft.com/" & exactVer & "/edgedriver_" & getPlatformString(svbaSystem) & ".zip")
        If VarType(result) = vbString Then GetCompatibleDriverVersion = result: Exit Function ' Return the error

        If result Then
            GetCompatibleDriverVersion = exactVer
        Else
            GetCompatibleDriverVersion = "Error: No Edge driver published yet for browser version " & exactVer
        End If
        Exit Function

    Case svbaBrowser.Chrome
        browserBuild = filterVersionParts(browserVersion, 3)
        verMajor = selectVersionPart(browserVersion, 1)

        If compareVersions(browserBuild, "115.0.5763") >= 0 Then
            'new Chrome for Testing api - latest patch for this exact build
            Url = "https://googlechromelabs.github.io/chrome-for-testing/LATEST_RELEASE_" & browserBuild
            respTxt = requestData(Url)
            If respTxt Like "Error*" Then GetCompatibleDriverVersion = respTxt: Exit Function
            
            If respTxt = "Release Not Found" Then
                'no exact build match - take the newest build <= browser build from the per-build json
                '(the major check below rejects a result that slipped back into the previous major)
                Url = "https://googlechromelabs.github.io/chrome-for-testing/latest-patch-versions-per-build.json"
                respTxt = requestData(Url)
                If respTxt Like "Error*" Then GetCompatibleDriverVersion = respTxt: Exit Function
                respTxt = findLatestChromeVersionFromBuild(respTxt, browserBuild)
            End If

            GetCompatibleDriverVersion = validateCompatibleVersion(respTxt, browser, browserVersion)
            Exit Function

        ElseIf verMajor = 115 Then
            'known gap: builds 115.0.5739 to 115.0.5762 have no corresponding ChromeDriver,
            'and 114.0.5735.90 is the documented driver for them - intentional cross-major exception
            GetCompatibleDriverVersion = "114.0.5735.90"
            Exit Function

        Else
            'legacy api (pre-115) - first try an exact build match
            Url = "https://chromedriver.storage.googleapis.com/LATEST_RELEASE_" & browserBuild
            respTxt = requestData(Url)
            If respTxt Like "Error*" Then GetCompatibleDriverVersion = respTxt: Exit Function

            If respTxt = "Release Not Found" Then
                'no exact build match (e.g. Dev/Canary) - fall back to the latest driver for the SAME major only
                Url = "https://chromedriver.storage.googleapis.com/LATEST_RELEASE_" & verMajor
                respTxt = requestData(Url)
                If respTxt Like "Error*" Then GetCompatibleDriverVersion = respTxt: Exit Function
            End If

            GetCompatibleDriverVersion = validateCompatibleVersion(respTxt, browser, browserVersion)
            Exit Function
        End If

    Case svbaBrowser.Firefox
        'geckodriver is not tied to the browser major - each release supports a range of Firefox versions
        'Firefox browser version has this pattern: 117.0 (x64 en-US)
        verMajor = selectVersionPart(browserVersion, 1)
        If Not IsNumeric(verMajor) Then GetCompatibleDriverVersion = "Error: Unrecognized Firefox version: " & browserVersion: Exit Function

        Url = "https://raw.githubusercontent.com/mozilla-firefox/firefox/main/testing/geckodriver/doc/Support.md"
        respTxt = requestData(Url)
        If respTxt = "Release Not Found" Then respTxt = "Error: Release Not Found"
        If respTxt Like "Error*" Then GetCompatibleDriverVersion = respTxt: Exit Function

        GetCompatibleDriverVersion = validateVersionResponse(findCompatibleGeckodriverInSupportMd(respTxt, CLng(verMajor)), browser)
    End Select
End Function

'@Description("Returns the installed Browser version, or the version of the browser executable at browserPath if given")
Public Function GetInstalledBrowserVersion(ByVal browser As svbaBrowser, Optional ByVal browserPath As String = vbNullString) As String
Attribute GetInstalledBrowserVersion.VB_Description = "Returns the installed Browser version, or the version of the browser executable at browserPath if given"
    Dim wsh As IWshRuntimeLibrary.WshShell
    Set wsh = New IWshRuntimeLibrary.WshShell 'CreateObject("WScript.Shell")
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim regkey As String
    Dim regKeyAlt As String
    Dim resp As String
    Dim exePath As String
    
    'a specific browser executable was given (e.g. a portable browser set in capabilities): its version is
    'the only one that matters - don't fall back to the installed browser, which Selenium won't launch
    If browserPath <> vbNullString Then
        browserPath = WebShared.getFullLocalPath(browserPath, , False)
        resp = getBrowserVersionFromPath(browser, browserPath)
        If resp = vbNullString Then resp = "Error: Could not determine the " & getBrowserString(browser) & " version from " & browserPath
        GetInstalledBrowserVersion = resp
        Exit Function
    End If
    
    'Chrome/Edge: prefer the version stamped on the browser executable - that is what Selenium will launch.
    'Direct registry version (below) is written by the browser when it RUNS, so after a background update applied while
    'the browser was closed it still reports the old version until the next launch
    If browser = svbaBrowser.Chrome Or browser = svbaBrowser.Edge Then
        exePath = getBrowserExePath(browser)
        If exePath <> vbNullString Then
            On Error Resume Next
            resp = findVersionInString(fso.GetFileVersion(exePath), browser)
            On Error GoTo 0
            If resp <> vbNullString Then
                GetInstalledBrowserVersion = resp
                Exit Function
            End If
        End If
    End If
    
    ' Get version directly from registry - only path for Firefox, fallback for Edge/Chrome
    Select Case browser
    Case svbaBrowser.Chrome
        regkey = "HKEY_CURRENT_USER\Software\Google\Chrome\BLBeacon\version"
        regKeyAlt = "HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Google\Update\Clients\{8A69D345-D564-463c-AFF1-A69D9E530F96}\pv"
    Case svbaBrowser.Edge
        regkey = "HKEY_CURRENT_USER\Software\Microsoft\Edge\BLBeacon\version"
        regKeyAlt = "HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{56EB18F8-B008-4CBD-B6D2-8C97FE7E9062}\pv"
    Case svbaBrowser.Firefox
        'Notes for FF - when first installed using the FF installer only the HKLM key exists - but a subsequent update from the browser creates the HKCU version as well
        'also, if running in 32-bit tB IDE the HKLM version redirects to potentially non-existent:
        'HKEY_LOCAL_MACHINE\SOFTWARE\Wow6432Node\Mozilla\Mozilla Firefox\CurrentVersion
        'but the HKCU version works in this case...
        regkey = "HKEY_LOCAL_MACHINE\SOFTWARE\Mozilla\Mozilla Firefox\CurrentVersion"
        regKeyAlt = "HKEY_CURRENT_USER\SOFTWARE\Mozilla\Mozilla Firefox\CurrentVersion"
    End Select

    'this throws error if key doesnt exist - report back to caller if browser isn't installed
    On Error Resume Next
    resp = wsh.RegRead(regkey)
    If Err.Number <> 0 Then
        'try again with the alternate key
        Err.Clear
        resp = wsh.RegRead(regKeyAlt)
        If Err.Number <> 0 Then resp = "Error: " & getBrowserString(browser) & " Browser Not Installed"
    End If

    GetInstalledBrowserVersion = resp
End Function

'@Description("Downloads and installs the specified Driver version")
Public Sub DownloadAndInstallDriver(ByVal browser As svbaBrowser, ByVal driverVersion As String, Optional ByVal driverPath As Variant, Optional ByVal platform As svbaPlatform = svbaSystem)
Attribute DownloadAndInstallDriver.VB_Description = "Downloads and installs the specified Driver version"
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim Url As String
    Dim zipName As String
    Dim zipMember As String
    Dim exeName As String
    Dim tmpFolder As String
    Dim tmpZipPath As String
    Dim tmpDriverPath As String
    Dim backupPath As String
    Dim installedVer As String
    Dim platformString As String
    Dim checkedVersion As String
    Dim errNum As Long, errSrc As String, errDesc As String
    Dim dlErr As String

    'validate/normalize the requested version before it is used to build a download URL
    checkedVersion = validateVersionResponse(driverVersion, browser)
    If Left$(checkedVersion, 5) = "Error" Then Err.Raise 1, "WebDriverManager", _
        "Error in DownloadAndInstallDriver: driverVersion not valid (" & driverVersion & ")"
    driverVersion = checkedVersion

    If IsMissing(driverPath) Then
        Select Case browser
        Case svbaBrowser.Chrome: driverPath = ".\chromedriver.exe"
        Case svbaBrowser.Edge: driverPath = ".\msedgedriver.exe"
        Case svbaBrowser.Firefox: driverPath = ".\geckodriver.exe"
        End Select
    End If
    driverPath = WebShared.getFullLocalPath(driverPath, mDefaultDriverFolder, False)

    platformString = getPlatformString(platform)

    Select Case browser
    Case svbaBrowser.Chrome
        If compareVersions(filterVersionParts(driverVersion, 3), "115.0.5763") >= 0 Then
            'Chrome for Testing download api
            Url = "https://storage.googleapis.com/chrome-for-testing-public/" & driverVersion & "/" & platformString & "/chromedriver-" & platformString & ".zip"
            zipName = "chromedriver-" & platformString & ".zip"
            zipMember = "chromedriver-" & platformString & "\chromedriver.exe"
        Else
            'legacy download api - no 64-bit version available for drivers before 115.0.5763
            Url = "https://chromedriver.storage.googleapis.com/" & driverVersion & "/chromedriver_win32.zip"
            zipName = "chromedriver_win32.zip"
            zipMember = "chromedriver.exe"
        End If
    Case svbaBrowser.Edge
        Url = "https://msedgedriver.microsoft.com/" & driverVersion & "/edgedriver_" & platformString & ".zip"
        zipName = "edgedriver_" & platformString & ".zip"
        zipMember = "msedgedriver.exe"
    Case svbaBrowser.Firefox
        Url = "https://github.com/mozilla/geckodriver/releases/download/v" & driverVersion & "/geckodriver-v" & driverVersion & "-" & platformString & ".zip"
        zipName = "geckodriver-v" & driverVersion & "-" & platformString & ".zip"
        zipMember = "geckodriver.exe"
    End Select
    exeName = Mid$(zipMember, InStrRev(zipMember, "\") + 1)

    On Error GoTo failed

    'private, uniquely-named staging folder - no collision with user folders or concurrent installs
    tmpFolder = createUniqueTempFolder()
    tmpZipPath = tmpFolder & "\" & zipName
    tmpDriverPath = tmpFolder & "\" & exeName

    If Not downloadToFile(Url, tmpZipPath, , dlErr) Then Err.Raise 1, "WebDriverManager", "Error: Driver download not successful - " & dlErr
    If Not fso.FileExists(tmpZipPath) Then Err.Raise 1, "WebDriverManager", "Error: Driver Download Not Successful"

    extractDriverFromZip tmpZipPath, tmpFolder, zipMember
    If Not fso.FileExists(tmpDriverPath) Then Err.Raise 1, "WebDriverManager", "Error: Driver not found in downloaded package"

    'remove backups left by earlier installs whose driver processes have since exited
    deleteDriverBackups driverPath

    'move the current driver aside instead of killing the processes using it - Windows allows renaming
    'a running exe (but not overwriting or deleting it), and running sessions keep working off the renamed file
    If fso.FileExists(driverPath) Then
        backupPath = uniqueBackupPath(driverPath)
        rename driverPath, backupPath
    End If

    fso.CopyFile tmpDriverPath, driverPath, True

    'post-install check: the file now at driverPath must report exactly the requested version
    installedVer = GetInstalledDriverVersion(browser, driverPath)
    If CheckCompatibilityLevel(installedVer, driverVersion) <> svbaExactMatch Then
        Err.Raise 1, "WebDriverManager", "Error: Installed driver reports version '" & installedVer & "', expected " & driverVersion
    End If

    'success - remove the backup now if nothing is using it (otherwise the next install/delete will)
    If backupPath <> vbNullString Then deleteFileSafe backupPath
    deleteFolderSafe tmpFolder
    Exit Sub

failed:
    errNum = Err.Number: errSrc = Err.Source: errDesc = Err.Description
    On Error GoTo -1            'leave the active-handler state so the cleanup below can trap its own errors
    On Error Resume Next
    'roll back: if the previous driver was moved aside, put it back
    If backupPath <> vbNullString Then
        If fso.FileExists(backupPath) Then
            If fso.FileExists(driverPath) Then fso.DeleteFile driverPath, True
            rename backupPath, driverPath
        End If
    End If
    deleteFolderSafe tmpFolder
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Sub

'@Description("Returns the folder path to Florent Breheret's SeleniumBasic application in local AppData, assuming that it is installed")
Public Function GetSeleniumBasicFolderPath() As String
Attribute GetSeleniumBasicFolderPath.VB_Description = "Returns the folder path to Florent Breheret's SeleniumBasic application in local AppData, assuming that it is installed"
    'this may be of use for updating drivers for SeleniumBasic
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    GetSeleniumBasicFolderPath = expandEnvironVariable("%LocalAppData%") & "\SeleniumBasic\"
    If Not fso.FolderExists(GetSeleniumBasicFolderPath) Then Err.Raise 1, , "Error in GetSeleniumBasicFolderPath: SeleniumBasic not installed in the expected location"
End Function

'@Description("Returns the folder path to the Temp folder in local AppData")
Public Function GetUserTempFolderPath() As String
Attribute GetUserTempFolderPath.VB_Description = "Returns the folder path to the Temp folder in local AppData"
    GetUserTempFolderPath = expandEnvironVariable("%LocalAppData%") & "\Temp\"
End Function

'@Description("Returns the folder path to the local Downloads folder")
Public Function GetDownloadsFolderPath() As String
Attribute GetDownloadsFolderPath.VB_Description = "Returns the folder path to the local Downloads folder"
    Dim oShell As Shell32.Shell: Set oShell = New Shell32.Shell
    GetDownloadsFolderPath = oShell.Namespace("shell:Downloads").Self.Path
End Function

'@Description("Deletes the Edge Driver from the specified path")
Public Sub DeleteEdgeDriver(Optional ByVal driverPath As String = "msedgedriver.exe")
Attribute DeleteEdgeDriver.VB_Description = "Deletes the Edge Driver from the specified path"
    deleteDriver driverPath
End Sub

'@Description("Deletes the Chrome Driver from the specified path")
Public Sub DeleteChromeDriver(Optional ByVal driverPath As String = "chromedriver.exe")
Attribute DeleteChromeDriver.VB_Description = "Deletes the Chrome Driver from the specified path"
    deleteDriver driverPath
End Sub

'@Description("Deletes the Firefox Driver from the specified path")
Public Sub DeleteFirefoxDriver(Optional ByVal driverPath As String = "geckodriver.exe")
Attribute DeleteFirefoxDriver.VB_Description = "Deletes the Firefox Driver from the specified path"
    deleteDriver driverPath
End Sub

'@Description("Returns the full path of the installed browser executable for a release channel, or an empty string if that channel isn't installed in its standard location. Pass the result as browserPath to WebDriver.Start* to automate that channel")
Public Function GetBrowserPath(ByVal browser As svbaBrowser, Optional ByVal channel As svbaChannel = svbaStable) As String
Attribute GetBrowserPath.VB_Description = "Returns the full path of the installed browser executable for a release channel, or an empty string if that channel isn't installed in its standard location. Pass the result as browserPath to WebDriver.Start* to automate that channel"
    GetBrowserPath = findBrowserExe(browser, channel)
End Function

'---------------------- Private Helper Functions ----------------------

Private Function getBrowserExePath(ByVal browser As svbaBrowser) As String
    'automatic detection (Chrome/Edge): Stable is always preferred - when installed, it is what the driver
    'launches by default. only if no Stable install exists are Beta, Dev and Canary tried, in that order.
    'App Paths is deliberately NOT used: it is shared by all channels and holds whichever installer wrote
    'it last, so it can point to a channel Selenium won't launch.
    Dim ch As Variant
    If browser = svbaBrowser.Firefox Then Exit Function    'Firefox detection uses its registry keys
    For Each ch In Array(svbaStable, svbaBeta, svbaDev, svbaCanary)
        getBrowserExePath = findBrowserExe(browser, ch)
        If getBrowserExePath <> vbNullString Then Exit Function
    Next ch
End Function

Private Function findBrowserExe(ByVal browser As svbaBrowser, ByVal channel As svbaChannel) As String
    'searches the standard install locations of ONE release channel; returns vbNullString if not found
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim relPath As String
    Dim b As Variant
    Dim p As String

    Select Case browser
    Case svbaBrowser.Chrome
        Select Case channel
        Case svbaStable: relPath = "\Google\Chrome\Application\chrome.exe"
        Case svbaBeta:   relPath = "\Google\Chrome Beta\Application\chrome.exe"
        Case svbaDev:    relPath = "\Google\Chrome Dev\Application\chrome.exe"
        Case svbaCanary: relPath = "\Google\Chrome SxS\Application\chrome.exe"
        End Select
    Case svbaBrowser.Edge
        Select Case channel
        Case svbaStable: relPath = "\Microsoft\Edge\Application\msedge.exe"
        Case svbaBeta:   relPath = "\Microsoft\Edge Beta\Application\msedge.exe"
        Case svbaDev:    relPath = "\Microsoft\Edge Dev\Application\msedge.exe"
        Case svbaCanary: relPath = "\Microsoft\Edge SxS\Application\msedge.exe"
        End Select
    Case svbaBrowser.Firefox
        Select Case channel
        Case svbaStable: relPath = "\Mozilla Firefox\firefox.exe"
        Case svbaDev:    relPath = "\Firefox Developer Edition\firefox.exe"
        Case svbaCanary: relPath = "\Firefox Nightly\firefox.exe"
        'svbaBeta: Firefox Beta installs into the same "Mozilla Firefox" folder as the release by default,
        'so it can't be told apart by location - returns vbNullString
        End Select
    End Select
    If relPath = vbNullString Then Exit Function

    'per-user install first, then machine-wide; variables are expanded Unicode-safe
    For Each b In Array("%LocalAppData%", "%ProgramFiles%", "%ProgramFiles(x86)%", "%ProgramW6432%")
        p = expandEnvironVariable(b & relPath)
        'skips paths whose variable is undefined (left as "%Var%\..." by the expansion)
        If p Like "?:\*" Then
            If fso.FileExists(p) Then findBrowserExe = p: Exit Function
        End If
    Next b
End Function

Private Function getBrowserVersionFromPath(ByVal browser As svbaBrowser, ByVal exePath As String) As String
    'reads the version of a specific browser executable (e.g. a portable browser set in capabilities).
    'order: version resource stamped on the exe, then a fallback that doesn't depend on it:
    '  Chrome/Edge - the versioned folder next to the exe (e.g. Application\157.0.4341.60\)
    '  Firefox     - Version= in the [App] section of application.ini next to firefox.exe
    'returns vbNullString if the version can't be determined
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim oRegExp As RegExp: Set oRegExp = New RegExp
    Dim folder As String
    Dim ver As String
    Dim sf As Variant
    Dim txt As String
    Dim matches As MatchCollection

    If Not fso.FileExists(exePath) Then Exit Function
    folder = fso.GetParentFolderName(exePath)

    '1) version resource on the exe
    On Error Resume Next
    ver = fso.GetFileVersion(exePath)
    On Error GoTo 0

    Select Case browser
    Case svbaBrowser.Chrome, svbaBrowser.Edge
        ver = findVersionInString(ver, browser)              'must be a full 4-part version
        If ver <> vbNullString Then getBrowserVersionFromPath = ver: Exit Function

        '2) Chromium keeps its binaries in a folder named after the version, next to the exe.
        'if more than one exists (an update staged but not yet applied) take the highest
        On Error Resume Next
        For Each sf In fso.GetFolder(folder).SubFolders
            If Left$(validateVersionResponse(sf.Name, browser), 5) <> "Error" Then
                If ver = vbNullString Then
                    ver = sf.Name
                ElseIf compareVersions(sf.Name, ver) > 0 Then
                    ver = sf.Name
                End If
            End If
        Next sf
        On Error GoTo 0
        getBrowserVersionFromPath = ver

    Case svbaBrowser.Firefox
        oRegExp.Pattern = "^\d+(\.\d+)+"                        'only the major is used downstream
        If oRegExp.test(ver) Then getBrowserVersionFromPath = oRegExp.execute(ver)(0): Exit Function

        '2) application.ini ships with every Firefox build, installed or portable
        On Error Resume Next
        With fso.OpenTextFile(folder & "\application.ini")
            txt = .ReadAll
            .Close
        End With
        On Error GoTo 0
        oRegExp.Multiline = True
        oRegExp.IgnoreCase = True
        oRegExp.Pattern = "^\s*Version\s*=\s*(\d+(\.\d+)*)"   'anchored, so MinVersion=/MaxVersion= don't match
        Set matches = oRegExp.execute(txt)
        If matches.Count > 0 Then getBrowserVersionFromPath = matches(0).SubMatches(0)
    End Select
End Function


Private Function readDriverCache(ByVal fullDriverPath As String, ByRef browserMajor As String, _
                                 ByRef driverVersion As String, ByRef checkedOn As Date) As Boolean
    'returns False on any problem - a bad cache just means "make the request"
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim cachePath As String
    Dim parts As Variant
    Dim d As String

    On Error GoTo fail
    cachePath = fullDriverPath & ".svba-cache"
    If Not fso.FileExists(cachePath) Then Exit Function

    Dim txt As String
    With fso.OpenTextFile(cachePath)
        txt = .ReadAll
        .Close
    End With
    parts = Split(Trim$(txt), "|")
    
    If UBound(parts) <> 2 Then Exit Function

    d = parts(2)
    If Len(d) = 0 Or d Like "*[!0-9]*" Then Exit Function      'must be all digits (a serial day number)

    browserMajor = parts(0)
    driverVersion = parts(1)
    checkedOn = CDate(CLng(d))
    readDriverCache = True
fail:
End Function

Private Sub writeDriverCache(ByVal fullDriverPath As String, ByVal browserMajor As String, ByVal driverVersion As String)
    'best effort - failing to write the cache must never break the caller
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    On Error Resume Next
    With fso.CreateTextFile(fullDriverPath & ".svba-cache", True)
        'date stored as its serial day number - an integer, so no locale, calendar or separator is involved
        .Write browserMajor & "|" & driverVersion & "|" & CStr(CLng(Date))
        .Close
    End With
End Sub

Private Function findCompatibleGeckodriverInSupportMd(ByVal mdText As String, ByVal firefoxMajor As Long) As String
    'parses the HTML table embedded in geckodriver's Support.md and returns the first (most recent)
    'geckodriver release whose [min, max] Firefox range contains firefoxMajor
    'tolerant of omitted closing tags (</td>, </tr>), tag attributes, and whitespace/line breaks;
    'header rows use <th> and are skipped automatically
    Dim oRegExp As RegExp: Set oRegExp = New RegExp
    Dim matches As MatchCollection
    Dim match As match
    Dim sep As String
    Dim maxFx As String

    sep = "\s*(?:</td>\s*)?<td[^>]*>\s*"   'cell boundary, with or without a closing </td>

    oRegExp.Global = True
    oRegExp.IgnoreCase = True
    oRegExp.Pattern = "<tr[^>]*>\s*<td[^>]*>\s*(\d+\.\d+\.\d+)" & _
                      sep & "[^<]*" & _
                      sep & "(\d+)[^<]*" & _
                      sep & "([^<\s]+)"
    '  SubMatches(0) = geckodriver version, (1) = min Firefox major, (2) = max Firefox ("n/a" or a number)

    Set matches = oRegExp.execute(mdText)
    If matches.Count = 0 Then findCompatibleGeckodriverInSupportMd = "Error: Could not parse geckodriver support table": Exit Function

    For Each match In matches
        If firefoxMajor >= CLng(match.SubMatches(1)) Then
            maxFx = match.SubMatches(2)
            If Not IsNumeric(maxFx) Then
                findCompatibleGeckodriverInSupportMd = match.SubMatches(0): Exit Function
            ElseIf firefoxMajor <= CLng(maxFx) Then
                findCompatibleGeckodriverInSupportMd = match.SubMatches(0): Exit Function
            End If
        End If
    Next match

    findCompatibleGeckodriverInSupportMd = "Error: No geckodriver release supports Firefox " & firefoxMajor
End Function

Private Function isUnknownVersion(ByVal versionString As String) As Boolean
    versionString = Trim$(versionString)
    isUnknownVersion = (versionString = vbNullString) _
                    Or (versionString = verDriverNotFound) _
                    Or (versionString = verBrowserNotFound) _
                    Or (versionString Like "Error*")
End Function

'---------------------- Response Validation ----------------------
Private Function validateVersionResponse(ByVal respTxt As Variant, ByVal browser As svbaBrowser) As String
    'normalizes a version string received from (or parsed out of) a server response and confirms
    'that the ENTIRE response is a well-formed version - returns the clean version or an "Error..." string.
    'guards against captive portals/proxies/content filters that answer HTTP 200 with an HTML page,
    'and against stray BOM/CR/LF/whitespace that would otherwise end up inside a download URL
    Dim s As String
    Dim excerpt As String
    Dim expectedParts As Long
    Dim oRegExp As RegExp

    If IsEmpty(respTxt) Or IsNull(respTxt) Then validateVersionResponse = "Error: Empty response from server": Exit Function
    s = CStr(respTxt)

    'pass through errors already produced upstream (e.g. by requestData)
    If s Like "Error*" Then validateVersionResponse = s: Exit Function
    If s = "Release Not Found" Then validateVersionResponse = "Error: Release Not Found": Exit Function

    'strip BOM, nulls and all whitespace - a legitimate version contains none of these
    s = Replace$(s, ChrW$(&HFEFF&), vbNullString)
    s = Replace$(s, vbNullChar, vbNullString)
    s = Replace$(s, vbCr, vbNullString)
    s = Replace$(s, vbLf, vbNullString)
    s = Replace$(s, vbTab, vbNullString)
    s = Replace$(s, " ", vbNullString)

    Select Case browser
    Case svbaBrowser.Chrome, svbaBrowser.Edge
        expectedParts = 4   'e.g. 131.0.6778.85
    Case svbaBrowser.Firefox
        expectedParts = 3   'e.g. 0.36.0
    End Select

    Set oRegExp = New RegExp
    oRegExp.Pattern = "^\d+(\.\d+){" & (expectedParts - 1) & "}$"

    If oRegExp.test(s) Then
        validateVersionResponse = s
    Else
        'include a short single-line excerpt to help diagnose (e.g. a proxy login page)
        excerpt = Replace$(Replace$(CStr(respTxt), vbCr, " "), vbLf, " ")
        validateVersionResponse = "Error: Unexpected response from " & getBrowserString(browser) & _
            " driver server: " & Left$(excerpt, 80)
    End If
End Function

Private Function validateCompatibleVersion(ByVal respTxt As Variant, ByVal browser As svbaBrowser, ByVal browserVersion As String) As String
    'validates a driver version string AND enforces that its major version matches the browser's -
    'Chromium-based drivers refuse to start a browser of a different major version, so installing
    'one is never better than leaving the current driver alone and reporting an error
    Dim ver As String
    Dim browserMajor As String

    ver = validateVersionResponse(respTxt, browser)
    If Left$(ver, 5) = "Error" Then validateCompatibleVersion = ver: Exit Function

    browserMajor = selectVersionPart(browserVersion, 1)
    If selectVersionPart(ver, 1) <> browserMajor Then
        validateCompatibleVersion = "Error: No " & getBrowserString(browser) & _
            " driver published yet for browser major version " & browserMajor & " (server returned " & ver & ")"
        Exit Function
    End If

    validateCompatibleVersion = ver
End Function

Private Function urlExists(ByVal Url As String) As Variant
    'HEAD request - returns True/False, or an "Error..." string if the server could not be reached
    Dim resp As Variant
    resp = requestData(Url, , "HEAD")
    If resp = "Release Not Found" Then
        urlExists = False
    ElseIf resp Like "Error*" Then
        urlExists = resp
    Else
        urlExists = True
    End If
End Function

' Extracts a single member from a zip into destFolder, flattened.
' Prefers bundled tar.exe (bsdtar): synchronous and not flagged by AV.
' Falls back to Shell32 if tar.exe is missing or fails.
' NOTE: zipPath must be located in destFolder (true for DownloadAndInstallDriver)
Private Sub extractDriverFromZip(ByVal zipPath As String, ByVal destFolder As String, ByVal member As String)
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim destNoSlash As String
    Dim memberFwd As String
    Dim stripCount As Long
    Dim tarPath As String

    destNoSlash = destFolder
    If Right$(destNoSlash, 1) = "\" Then destNoSlash = Left$(destNoSlash, Len(destNoSlash) - 1)

    'zip entries use "/"; strip leading dirs so the exe lands flat
    memberFwd = Replace(member, "\", "/")
    stripCount = Len(memberFwd) - Len(Replace(memberFwd, "/", ""))

    tarPath = getTarPath()

    If tarPath <> vbNullString Then
        Dim wsh As IWshRuntimeLibrary.WshShell: Set wsh = New IWshRuntimeLibrary.WshShell
        Dim cmd As String
        Dim prevDir As String
        Dim rc As Long

        'tar.exe parses its command line in the ANSI code page, so a path containing characters outside
        'it (e.g. a Unicode user name in %TEMP%) can't be opened. Run tar from INSIDE destFolder with only
        'relative, ASCII arguments instead - the working directory itself is set via a Unicode API.
        cmd = """" & tarPath & """ -xf """ & fso.GetFileName(zipPath) & """"
        If stripCount > 0 Then cmd = cmd & " --strip-components=" & stripCount
        cmd = cmd & " """ & memberFwd & """"

        rc = -1
        prevDir = wsh.CurrentDirectory
        On Error Resume Next
        wsh.CurrentDirectory = destNoSlash
        If Err.Number = 0 Then rc = wsh.Run(cmd, 0, True)   'hidden, synchronous
        Err.Clear
        wsh.CurrentDirectory = prevDir                      'process-wide setting - always restore
        On Error GoTo 0

        If rc = 0 Then Exit Sub
        'tar failed - fall through to the Shell32 method
    End If

    'Shell32 compressed-folder copy (legacy systems, or tar failure)
    Dim shll As Shell32.Shell: Set shll = New Shell32.Shell
    Dim target As String
    Dim waited As Long
    target = destNoSlash & "\" & fso.GetFileName(memberFwd)
    shll.Namespace(destNoSlash).CopyHere shll.Namespace(zipPath).Items.Item(member)
    'CopyHere may be async - wait until the expected file appears
    Do While Not fso.FileExists(target)
        WebShared.SleepWinAPI 50
        waited = waited + 50
        If waited > 5000 Then Err.Raise 1, "WebDriverManager", "Error: zip extraction failed or timed out"
    Loop
End Sub

Private Function getTarPath() As String
    'returns the fully-qualified path to the Windows-bundled tar.exe (bsdtar), or vbNullString if absent
    'tar.exe ships with Windows 10 1803+ / Windows 11 in both System32 and SysWOW64, so this
    'resolves correctly whether the host process is 32- or 64-bit (WOW64 file system redirection)
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim candidate As String
    candidate = expandEnvironVariable("%SystemRoot%") & "\System32\tar.exe"
    If fso.FileExists(candidate) Then getTarPath = candidate
End Function

Private Sub deleteDriver(ByVal driverPath As String)
    'removes the driver without terminating processes that may be using it: move it aside first
    '(allowed even while running), then try to delete the moved copy - if a driver process still has it
    'open, the copy is left behind and cleaned up by the next install/delete
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim backupPath As String

    driverPath = WebShared.getFullLocalPath(driverPath, mDefaultDriverFolder, False)
    deleteDriverBackups driverPath

    If fso.FileExists(driverPath) Then
        backupPath = uniqueBackupPath(driverPath)
        rename driverPath, backupPath
        deleteFileSafe backupPath
    End If

    deleteFileSafe driverPath & ".svba-cache"   'Firefox check cache, if present
End Sub

Private Function createUniqueTempFolder() As String
    'creates and returns a uniquely-named folder under %TEMP% (no trailing backslash)
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim base As String
    Dim p As String
    Dim i As Long

    base = expandEnvironVariable("%TEMP%")
    If Left$(base, 1) = "%" Then base = expandEnvironVariable("%LocalAppData%") & "\Temp"

    Randomize
    For i = 1 To 20
        p = base & "\SeleniumVBA_" & Format$(Now, "yyyymmddhhnnss") & "_" & CStr(Int(Rnd * 1000000))
        On Error Resume Next
        fso.CreateFolder p          'fails if the name is taken (e.g. a concurrent install) - just retry
        If Err.Number = 0 Then createUniqueTempFolder = p: Exit Function
        Err.Clear
        On Error GoTo 0
    Next i
    Err.Raise 1, "WebDriverManager", "Error: Could not create a temporary folder in " & base
End Function

Private Function uniqueBackupPath(ByVal driverPath As String) As String
    'e.g. C:\...\chromedriver.exe.20261119154900.old  (plus a counter if that name is taken)
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim stem As String
    Dim i As Long

    stem = driverPath & "." & Format$(Now, "yyyymmddhhnnss")
    uniqueBackupPath = stem & ".old"
    Do While fso.FileExists(uniqueBackupPath)
        i = i + 1
        uniqueBackupPath = stem & "_" & i & ".old"
    Loop
End Function

Private Sub deleteDriverBackups(ByVal driverPath As String)
    'best effort: deletes <driver>.<stamp>.old files; ones still held by a running driver are skipped
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim baseName As String
    Dim f As Variant
    Dim names As Collection: Set names = New Collection
    Dim n As Variant

    On Error Resume Next
    baseName = LCase$(fso.GetFileName(driverPath))
    For Each f In fso.GetFolder(fso.GetParentFolderName(driverPath)).Files
        'plain string tests rather than Like, so "[", "#", "?" in a file name can't act as wildcards
        If Left$(LCase$(f.Name), Len(baseName) + 1) = baseName & "." And LCase$(Right$(f.Name, 4)) = ".old" Then
            names.Add f.Path        'collect first - don't delete while enumerating
        End If
    Next f
    For Each n In names
        deleteFileSafe CStr(n)
    Next n
End Sub

Private Sub deleteFileSafe(ByVal filePath As String)
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    On Error Resume Next
    If fso.FileExists(filePath) Then fso.DeleteFile filePath, True
End Sub

Private Sub deleteFolderSafe(ByVal folderPath As String)
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    If folderPath = vbNullString Then Exit Sub
    On Error Resume Next
    If fso.FolderExists(folderPath) Then fso.DeleteFolder folderPath, True
End Sub

Private Function requestData(ByVal Url As String, Optional maxTries As Long = 20, Optional ByVal method As String = "GET") As Variant
    'see https://github.com/GCuser99/SeleniumVBA/discussions/29#discussioncomment-3673682
    Dim client As MSXML2.XMLHTTP60: Set client = New MSXML2.XMLHTTP60
    Dim try As Long
    Dim status As Long

    'try until a connection to server is established, up to a maximum # of tries
    For try = 1 To maxTries

        On Error Resume Next
        Err.Clear
        client.Open method, Url, False
        'XMLHTTP60 goes through the WinINet cache - ask for a fresh answer ("LATEST" files change over time)
        client.setRequestHeader "Cache-Control", "no-cache"
        client.setRequestHeader "Pragma", "no-cache"
        client.send                 'synchronous: returns when the request has completed or failed
        status = client.status      'raises if no response was received at all
        If Err.Number <> 0 And status = 0 Then
            requestData = "Error: " & Err.Description
            Exit Function
        End If
        On Error GoTo 0

        Select Case status
        Case 200
            requestData = client.responseText
            Exit Function
        Case 404
            requestData = "Release Not Found"
            Exit Function
        Case 12007
            requestData = "Error: No Internet Connection"
            Exit Function
        Case 12029, 12031
            'Don't exit loop - make another try to see if we can connect
            WebShared.SleepWinAPI 50
        Case Else 'an unexpected error
            requestData = "Error: Status= " & status & ", " & "Response= " & client.responseText
            Exit Function
        End Select

    Next try
    'if here then had too many 12029/12031's
    requestData = "Error: Cannot Connect to Server"
End Function

Private Function getBrowserString(ByVal val As svbaBrowser) As String
    Select Case val
    Case svbaBrowser.Edge
        getBrowserString = "Edge"
    Case svbaBrowser.Chrome
        getBrowserString = "Chrome"
    Case svbaBrowser.Firefox
        getBrowserString = "Firefox"
    End Select
End Function

Private Function getPlatformString(ByVal platform As svbaPlatform) As String
    Select Case platform
    Case svbaPlatform.svbaSystem
        If InStr(GetObject("winmgmts:Win32_OperatingSystem=@").OSArchitecture, "64") Then
            getPlatformString = "win64"
        Else
            getPlatformString = "win32"
        End If
    Case svbaPlatform.svbaWin32
        getPlatformString = "win32"
    Case svbaPlatform.svbaWin64
        getPlatformString = "win64"
    End Select
End Function

Private Function getChannelString(ByVal val As svbaChannel) As String
    Select Case val
    Case svbaChannel.svbaStable
        getChannelString = "Stable"
    Case svbaChannel.svbaDev
        getChannelString = "Dev"
    Case svbaChannel.svbaBeta
        getChannelString = "Beta"
    Case svbaChannel.svbaCanary
        getChannelString = "Canary"
    End Select
End Function

Private Sub rename(ByVal sourcePath As String, ByVal destPath As String)
    'internal use only: renames a driver file to/from its .old backup in the SAME folder.
    'both arguments are full absolute paths built by this class.
    'Unicode-safe (W API) and works on a running exe, which Windows allows to be renamed.
    'flags = 0: no REPLACE_EXISTING (fails rather than overwrites if destPath exists) and no
    'COPY_ALLOWED (can never silently turn into copy+delete, which would fail on a running exe)
    Dim lastErr As Long
    If MoveFileExW(StrPtr(sourcePath), StrPtr(destPath), 0) = 0 Then
        lastErr = Err.LastDllError
        Err.Raise 1, "WebDriverManager", "Error: Could not rename '" & sourcePath & "' to '" & _
            destPath & "' (Win32 error " & lastErr & ")"
    End If
End Sub

Private Function runHiddenCapture(ByVal exePath As String, ByVal args As String) As String
    'runs a console program with no visible window and returns what it wrote to stdout
    '(stdout goes through a temp file - WshShell.Run can hide the window but can't capture output)
    Dim wsh As IWshRuntimeLibrary.WshShell: Set wsh = New IWshRuntimeLibrary.WshShell
    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim tmpFolder As String
    Dim outFile As String
    Dim cmd As String
    Dim errNum As Long, errSrc As String, errDesc As String

    On Error GoTo failed
    tmpFolder = createUniqueTempFolder()
    outFile = tmpFolder & "\stdout.txt"

    'cmd /c ""<exe>" <args> > "<file>"" - cmd strips the outer quotes, the inner ones survive.
    'stdout only (2>nul), matching what Exec(...).StdOut.ReadAll returned before
    cmd = """" & expandEnvironVariable("%ComSpec%") & """ /d /c """"" & exePath & """ " & args & _
          " > """ & outFile & """ 2>nul"""
    wsh.Run cmd, 0, True                'hidden, wait for exit

    On Error Resume Next                'no/empty output => "" (ReadAll raises on an empty file)
    With fso.OpenTextFile(outFile)
        runHiddenCapture = .ReadAll
        .Close
    End With
    On Error GoTo 0

    deleteFolderSafe tmpFolder
    Exit Function

failed:
    errNum = Err.Number: errSrc = Err.Source: errDesc = Err.Description
    On Error GoTo -1
    deleteFolderSafe tmpFolder
    Err.Raise errNum, errSrc, errDesc
End Function

'---------------------- RegExp Json Parser Functions ----------------------

Private Function findLatestChromeVersionFromBuild(ByVal jsonString As String, ByVal browserBuild As String) As String
    'finds the MOST RECENT chrome driver version whose build is <= the input browser build
    'does not assume any ordering of the json entries
    'returns vbNullString if no qualifying build is found (caller's validation turns that into an error)
    Dim oRegExp As RegExp: Set oRegExp = New RegExp
    Dim matches As MatchCollection
    Dim match As match
    Dim bestBuild As String
    Dim bestVersion As String

    oRegExp.Global = True
    oRegExp.Pattern = """(\d+\.\d+\.\d+)"":{""version"":""(\d+\.\d+\.\d+\.\d+)"""
    Set matches = oRegExp.execute(jsonString)

    For Each match In matches
        If compareVersions(match.SubMatches(0), browserBuild) <= 0 Then
            If bestBuild = vbNullString Then
                bestBuild = match.SubMatches(0)
                bestVersion = match.SubMatches(1)
            ElseIf compareVersions(match.SubMatches(0), bestBuild) > 0 Then
                bestBuild = match.SubMatches(0)
                bestVersion = match.SubMatches(1)
            End If
        End If
    Next match

    findLatestChromeVersionFromBuild = bestVersion
End Function

Private Function findLatestFirefoxVersion(ByVal jsonString As String) As String
    'finds the latest geckodriver version from the GitHub "latest release" json
    'primary: the release tag (e.g. "tag_name":"v0.37.1"); fallback: the win32 asset name
    Dim oRegExp As RegExp: Set oRegExp = New RegExp
    Dim matches As MatchCollection

    oRegExp.Global = False
    oRegExp.Pattern = """tag_name""\s*:\s*""v?(\d+\.\d+\.\d+)"""
    Set matches = oRegExp.execute(jsonString)

    If matches.Count = 0 Then
        oRegExp.Pattern = "geckodriver-v(\d+\.\d+\.\d+)-win32\.zip"
        Set matches = oRegExp.execute(jsonString)
    End If

    If matches.Count = 0 Then findLatestFirefoxVersion = "Error: Release Not Found": Exit Function
    findLatestFirefoxVersion = matches(0).SubMatches(0)
End Function

Private Function findVersionInString(ByVal stringToSearch As String, ByVal browser As svbaBrowser) As String
    'this function parses the input string for the version number substring
    Dim oRegExp As RegExp
    Dim matches As MatchCollection
    Dim searchPattern As String

    Select Case browser
    Case svbaBrowser.Chrome, svbaBrowser.Edge
        searchPattern = "\d+\.\d+\.\d+\.\d+"
    Case svbaBrowser.Firefox
        searchPattern = "\d+\.\d+\.\d+"
    End Select

    Set oRegExp = New RegExp
    oRegExp.Global = False
    oRegExp.Pattern = searchPattern

    Set matches = oRegExp.execute(stringToSearch)
    If matches.Count > 0 Then findVersionInString = matches(0)
End Function

'---------------------- Version String Math Functions ----------------------

Private Function compareVersions(ByVal ver1 As String, ByVal ver2 As String) As Long
    'returns 1 if ver1 > ver2
    'returns 0 if ver1 = ver2
    'returns -1 if ver1 < ver2
    Dim ver1PartsCount  As Long
    Dim ver2PartsCount  As Long
    Dim ver1parts As Variant
    Dim ver2parts As Variant
    Dim i As Long

    If ver1 = ver2 Then
        compareVersions = 0
        Exit Function
    End If
    
    'normalize version strings before compare

    'append 0 to string if ends in "."
    If Right$(ver1, 1) = "." Then ver1 = ver1 & "0"
    If Right$(ver2, 1) = "." Then ver2 = ver2 & "0"

    'make sure the version strings have same number of parts
    ver1PartsCount = countVersionParts(ver1)
    ver2PartsCount = countVersionParts(ver2)
    If ver1PartsCount <> ver2PartsCount Then
        If ver1PartsCount > ver2PartsCount Then
            For i = 1 To ver1PartsCount - ver2PartsCount
                ver2 = ver2 & ".0"
            Next i
        Else
            For i = 1 To ver2PartsCount - ver1PartsCount
                ver1 = ver1 & ".0"
            Next i
        End If
    End If

    'after normalization, check again if strings are equal
    If ver1 = ver2 Then
        compareVersions = 0
        Exit Function
    End If

    'split the strings into part arrays
    ver1parts = VBA.Split(ver1, ".")
    ver2parts = VBA.Split(ver2, ".")

    'compare each part until unequal, return 1 if ver1 > ver2, -1 otherwise
    For i = 0 To UBound(ver1parts)
        If CLng(ver1parts(i)) <> CLng(ver2parts(i)) Then
            compareVersions = Sgn(CLng(ver1parts(i)) - CLng(ver2parts(i)))
            Exit Function
        End If
    Next i
    
    'if we get here, then must be equal
    compareVersions = 0
End Function

Private Function filterVersionParts(ByVal versionString As String, ByVal numberOfPartsToKeep As Long) As String
    Dim verParts As Variant
    Dim i As Long
    verParts = VBA.Split(versionString, ".")
    If numberOfPartsToKeep >= UBound(verParts) + 1 Then
        filterVersionParts = versionString
        Exit Function
    End If
    versionString = verParts(0)
    For i = 1 To numberOfPartsToKeep - 1
        versionString = versionString & "." & verParts(i)
    Next i
    filterVersionParts = versionString
End Function

Private Function selectVersionPart(ByVal versionString As String, ByVal partNumber As Long) As String
    Dim verParts As Variant
    verParts = VBA.Split(versionString, ".")
    If partNumber > UBound(verParts) + 1 Then
        selectVersionPart = vbNullString
        Exit Function
    End If
    selectVersionPart = verParts(partNumber - 1)
End Function

Private Function countVersionParts(ByVal versionString As String) As Long
    countVersionParts = UBound(VBA.Split(versionString, ".")) + 1
End Function
