-- Source form for the compiled AppleScriptTask file installed as
-- ~/Library/Application Scripts/com.microsoft.Word/VisualTeXWord.scpt

use scripting additions
use framework "Foundation"

property runtimeSuffix : "Library/Application Scripts/com.microsoft.Word/VisualTeXRuntime"
property maximumRelativePathLength : 1024
property expectedHost : "word"
property numberingPreferenceFileName : "VisualTeXNumberingPreference.txt"
property conversionFontSizesFileName : "VisualTeXConversionFontSizes.txt"
property maximumFastOpenRequestBytes : 65536
property cachedVisualTeXExecutable : ""

on OpenVisualTeXSession(sessionId)
    try
        set safeSessionId to my validateSessionId(sessionId as text)
        if my publishPreparedSessionToResident(safeSessionId) then return "ok|resident-inbox"
        set visualTeXURL to "visualtex://office/open?session=" & safeSessionId
        my launchVisualTeXURL(visualTeXURL)
        return "ok|compat-url"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end OpenVisualTeXSession

on WriteAndOpenVisualTeXSession(argumentText)
    set startedAt to my monotonicSeconds()
    try
        set {requestedHost, sessionId, encodedData} to my splitTriple(argumentText as text)
        set safeHost to my validateHostName(requestedHost)
        set safeSessionId to my validateSessionId(sessionId)
        set targetPath to my absoluteRuntimePath("OfficeSessions/" & safeSessionId & "/request.json")
        set validatedAt to my monotonicSeconds()
        my writeEncodedFileAtomically(targetPath, encodedData)
        set writtenAt to my monotonicSeconds()
        if my publishPreparedSessionToResident(safeSessionId) then
            set launchedAt to my monotonicSeconds()
        else
            set visualTeXURL to "visualtex://office/open?session=" & safeSessionId
            my launchVisualTeXURL(visualTeXURL)
            set launchedAt to my monotonicSeconds()
        end if
        return "ok|host=" & safeHost & ";validationMs=" & my elapsedMilliseconds(startedAt, validatedAt) & ";writeMs=" & my elapsedMilliseconds(validatedAt, writtenAt) & ";launchMs=" & my elapsedMilliseconds(writtenAt, launchedAt) & ";totalMs=" & my elapsedMilliseconds(startedAt, launchedAt)
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end WriteAndOpenVisualTeXSession

on WriteFormulaRestoreAndOpenVisualTeXSession(argumentText)
    set startedAt to my monotonicSeconds()
    try
        set {requestedHost, sessionId, encodedRequest, encodedSource} to my splitQuadruple(argumentText as text)
        set safeHost to my validateHostName(requestedHost)
        set safeSessionId to my validateSessionId(sessionId)
        set sessionDirectory to "OfficeSessions/" & safeSessionId
        set requestPath to my absoluteRuntimePath(sessionDirectory & "/request.json")
        set sourcePath to my absoluteRuntimePath(sessionDirectory & "/formula-restore-source.txt")
        set validatedAt to my monotonicSeconds()
        my writeEncodedFileAtomically(requestPath, encodedRequest)
        my writeEncodedFileAtomically(sourcePath, encodedSource)
        set writtenAt to my monotonicSeconds()
        if my publishPreparedSessionToResident(safeSessionId) then
            set launchedAt to my monotonicSeconds()
        else
            set visualTeXURL to "visualtex://office/open?session=" & safeSessionId
            my launchVisualTeXURL(visualTeXURL)
            set launchedAt to my monotonicSeconds()
        end if
        return "ok|host=" & safeHost & ";validationMs=" & my elapsedMilliseconds(startedAt, validatedAt) & ";writeMs=" & my elapsedMilliseconds(validatedAt, writtenAt) & ";launchMs=" & my elapsedMilliseconds(writtenAt, launchedAt) & ";totalMs=" & my elapsedMilliseconds(startedAt, launchedAt)
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end WriteFormulaRestoreAndOpenVisualTeXSession

on ConvertOmmlBatch(argumentText)
    set startedAt to my monotonicSeconds()
    try
        set rawArgument to argumentText as text
        if rawArgument contains "|" then
            set {sessionId, encodedSource} to my splitPair(rawArgument)
        else
            set sessionId to rawArgument
            set encodedSource to ""
        end if
        set safeSessionId to my validateSessionId(sessionId)
        set sessionDirectory to "OfficeSessions/" & safeSessionId
        set inputPath to my absoluteRuntimePath(sessionDirectory & "/formula-restore-source.txt")
        set outputPath to my absoluteRuntimePath(sessionDirectory & "/omml-latex-result.txt")
        if encodedSource is not "" then
            my writeEncodedFileAtomically(inputPath, encodedSource)
        end if
        set writtenAt to my monotonicSeconds()
        set executablePath to "/Applications/VisualTeX.app/Contents/MacOS/visualtex"
        set fileManager to current application's NSFileManager's defaultManager()
        if not ((fileManager's isExecutableFileAtPath:executablePath) as boolean) then
            set executablePath to my runningVisualTeXExecutable()
        end if
        set errorPipe to current application's NSPipe's pipe()
        set convertTask to current application's NSTask's alloc()'s init()
        convertTask's setLaunchPath:executablePath
        convertTask's setArguments:{"--office-omml-to-latex-batch", inputPath, outputPath}
        convertTask's setStandardOutput:(current application's NSFileHandle's fileHandleWithNullDevice())
        convertTask's setStandardError:errorPipe
        convertTask's |launch|()
        convertTask's waitUntilExit()
        set finishedAt to my monotonicSeconds()
        if (convertTask's terminationStatus() as integer) is not 0 then
            set errorData to errorPipe's fileHandleForReading()'s readDataToEndOfFile()
            set errorText to current application's NSString's alloc()'s initWithData:errorData encoding:(current application's NSUTF8StringEncoding)
            if errorText is missing value then set errorText to "VisualTeX OMML conversion failed"
            error (errorText as text) number 7130
        end if
        set resultData to current application's NSData's dataWithContentsOfFile:outputPath
        if resultData is missing value or (resultData's |length|() as integer) is 0 then error "VisualTeX OMML conversion returned no result" number 7131
        set encodedResult to (resultData's base64EncodedStringWithOptions:0) as text
        set encodedResult to my replaceText(encodedResult, "+", "-")
        set encodedResult to my replaceText(encodedResult, "/", "_")
        repeat while encodedResult ends with "="
            if (count characters of encodedResult) is 1 then
                set encodedResult to ""
            else
                set encodedResult to text 1 thru -2 of encodedResult
            end if
        end repeat
        return "ok|writeMs=" & my elapsedMilliseconds(startedAt, writtenAt) & ";convertMs=" & my elapsedMilliseconds(writtenAt, finishedAt) & ";totalMs=" & my elapsedMilliseconds(startedAt, finishedAt) & "|" & encodedResult
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end ConvertOmmlBatch

on PrewarmVisualTeXApplication(hostName)
    set startedAt to my monotonicSeconds()
    try
        set safeHost to my validateHostName(hostName as text)
        -- Resolve a fully launched resident while Office itself is starting.
        -- This keeps every later formula click on the in-process AppKit fast path.
        set cachedVisualTeXExecutable to my runningVisualTeXExecutable()
        set finishedAt to my monotonicSeconds()
        return "ok|host=" & safeHost & ";prewarmMs=" & my elapsedMilliseconds(startedAt, finishedAt)
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end PrewarmVisualTeXApplication

on OpenVisualTeXApplication(ignoredValue)
    try
        do shell script "/usr/bin/open -b " & quoted form of "com.visualtex.studio"
        return "ok|1"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end OpenVisualTeXApplication

on EnsureVisualTeXDirectory(relativePath)
    try
        set targetPath to my absoluteRuntimePath(relativePath as text)
        my ensureDirectory(targetPath)
        return "ok|1"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end EnsureVisualTeXDirectory

on WriteVisualTeXFile(argumentText)
    try
        set {relativePath, encodedData} to my splitPair(argumentText as text)
        set targetPath to my absoluteRuntimePath(relativePath)
        my writeEncodedFileAtomically(targetPath, encodedData)
        return "ok|1"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end WriteVisualTeXFile

on WriteVisualTeXNumberingPreference(encodedData)
    try
        set targetPath to my numberingPreferencePath()
        my writeEncodedFileAtomically(targetPath, encodedData as text)
        return "ok|1"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end WriteVisualTeXNumberingPreference

on ReadVisualTeXNumberingPreference(ignoredValue)
    try
        set targetPath to my numberingPreferencePath()
        set fileManager to current application's NSFileManager's defaultManager()
        if not ((fileManager's fileExistsAtPath:targetPath) as boolean) then return "ok|"
        set preferenceData to current application's NSData's dataWithContentsOfFile:targetPath
        if preferenceData is missing value then error "VisualTeX could not read the numbering preference" number 7132
        if (preferenceData's |length|() as integer) > 1024 then error "VisualTeX numbering preference is too large" number 7133
        set encodedPreference to (preferenceData's base64EncodedStringWithOptions:0) as text
        set encodedPreference to my replaceText(encodedPreference, "+", "-")
        set encodedPreference to my replaceText(encodedPreference, "/", "_")
        repeat while encodedPreference ends with "="
            if (count characters of encodedPreference) is 1 then
                set encodedPreference to ""
            else
                set encodedPreference to text 1 thru -2 of encodedPreference
            end if
        end repeat
        return "ok|" & encodedPreference
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end ReadVisualTeXNumberingPreference

-- The Ribbon's custom number format box (VBA's InputBox on the Mac shows no Chinese and loses full-width text):
-- Base64URL UTF-8 of title, prompt, default answer, OK and Cancel labels separated by U+001F; answers
-- "ok|" & Base64URL of the text typed, "ok|" when cancelled.
on AskVisualTeXText(encodedData)
    try
        set normalizedData to my normalizeBase64Url(encodedData)
        set decodedData to current application's NSData's alloc()'s initWithBase64EncodedString:normalizedData options:0
        if decodedData is missing value then error "VisualTeX file bridge Base64URL payload is invalid" number 7125
        set decodedText to (current application's NSString's alloc()'s initWithData:decodedData encoding:4) as text
        set previousDelimiters to AppleScript's text item delimiters
        set AppleScript's text item delimiters to (character id 31)
        set fields to text items of decodedText
        set AppleScript's text item delimiters to previousDelimiters
        if (count fields) is not 5 then error "VisualTeX text request is invalid" number 7134
        set {titleText, promptText, defaultText, okLabel, cancelLabel} to fields
        try
            tell application "Microsoft Word"
                activate
                set answer to display dialog promptText default answer defaultText with title titleText buttons {cancelLabel, okLabel} default button 2 cancel button 1
            end tell
        on error errorMessage number errorNumber
            if errorNumber is -128 then return "ok|"
            error errorMessage number errorNumber
        end try
        set answerData to (current application's NSString's stringWithString:(text returned of answer))'s dataUsingEncoding:4
        set encodedAnswer to (answerData's base64EncodedStringWithOptions:0) as text
        set encodedAnswer to my replaceText(encodedAnswer, "+", "-")
        set encodedAnswer to my replaceText(encodedAnswer, "/", "_")
        set encodedAnswer to my replaceText(encodedAnswer, "=", "")
        return "ok|" & encodedAnswer
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end AskVisualTeXText

on WriteVisualTeXConversionFontSizes(encodedData)
    try
        set targetPath to my conversionFontSizesPath()
        my writeEncodedFileAtomically(targetPath, encodedData as text)
        return "ok|1"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end WriteVisualTeXConversionFontSizes

on ReadVisualTeXConversionFontSizes(ignoredValue)
    try
        set targetPath to my conversionFontSizesPath()
        set fileManager to current application's NSFileManager's defaultManager()
        if not ((fileManager's fileExistsAtPath:targetPath) as boolean) then return "ok|"
        set preferenceData to current application's NSData's dataWithContentsOfFile:targetPath
        if preferenceData is missing value then error "VisualTeX could not read the conversion font sizes" number 7132
        if (preferenceData's |length|() as integer) > 256 then error "VisualTeX conversion font sizes are too large" number 7133
        set encodedPreference to (preferenceData's base64EncodedStringWithOptions:0) as text
        set encodedPreference to my replaceText(encodedPreference, "+", "-")
        set encodedPreference to my replaceText(encodedPreference, "/", "_")
        repeat while encodedPreference ends with "="
            if (count characters of encodedPreference) is 1 then
                set encodedPreference to ""
            else
                set encodedPreference to text 1 thru -2 of encodedPreference
            end if
        end repeat
        return "ok|" & encodedPreference
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end ReadVisualTeXConversionFontSizes

on ReadVisualTeXImageInkCenter(formulaId)
    try
        set formulaId to formulaId as text
        if (count characters of formulaId) is not 36 then error "VisualTeX formula id is invalid" number 7134
        set fileManager to current application's NSFileManager's defaultManager()
        set executablePath to "/Applications/VisualTeX.app/Contents/MacOS/visualtex"
        if not ((fileManager's isExecutableFileAtPath:executablePath) as boolean) then
            set executablePath to my runningVisualTeXExecutable()
        end if
        set ratioText to do shell script quoted form of executablePath & " --office-image-ink-center " & quoted form of formulaId
        return "ok|" & ratioText
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end ReadVisualTeXImageInkCenter

on AppendVisualTeXFile(argumentText)
    try
        set {relativePath, encodedData} to my splitPair(argumentText as text)
        set targetPath to my absoluteRuntimePath(relativePath)
        set parentPath to do shell script "/usr/bin/dirname " & quoted form of targetPath
        my ensureDirectory(parentPath)
        set normalizedData to my normalizeBase64Url(encodedData)
        do shell script "umask 077; /usr/bin/printf %s " & quoted form of normalizedData & " | /usr/bin/base64 -D >> " & quoted form of targetPath & " && /bin/chmod 600 " & quoted form of targetPath
        return "ok|1"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end AppendVisualTeXFile

on ReadVisualTeXFile(relativePath)
    try
        set targetPath to my absoluteRuntimePath(relativePath as text)
        do shell script "/bin/test -f " & quoted form of targetPath
        set encodedData to do shell script "/usr/bin/base64 < " & quoted form of targetPath & " | /usr/bin/tr -d '\r\n'"
        set encodedData to my replaceText(encodedData, "+", "-")
        set encodedData to my replaceText(encodedData, "/", "_")
        repeat while encodedData ends with "="
            if (count characters of encodedData) is 1 then
                set encodedData to ""
            else
                set encodedData to text 1 thru -2 of encodedData
            end if
        end repeat
        return "ok|" & encodedData
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end ReadVisualTeXFile

on VisualTeXFileExists(relativePath)
    try
        set targetPath to my absoluteRuntimePath(relativePath as text)
        try
            do shell script "/bin/test -f " & quoted form of targetPath
            return "ok|1"
        on error
            return "ok|0"
        end try
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end VisualTeXFileExists

on DeleteVisualTeXFile(relativePath)
    try
        set targetPath to my absoluteRuntimePath(relativePath as text)
        do shell script "/bin/rm -f " & quoted form of targetPath
        return "ok|1"
    on error errorMessage number errorNumber
        return my errorResponse(errorNumber, errorMessage)
    end try
end DeleteVisualTeXFile

on absoluteRuntimePath(relativePath)
    set safeRelativePath to my validateRelativePath(relativePath)
    set rootPath to my ensureRuntimeRoot()
    return rootPath & "/" & safeRelativePath
end absoluteRuntimePath

on ensureRuntimeRoot()
    set homePath to POSIX path of (path to home folder)
    set rootPath to homePath & runtimeSuffix
    my ensureDirectory(rootPath)
    return rootPath
end ensureRuntimeRoot

on numberingPreferencePath()
    set homePath to POSIX path of (path to home folder)
    return homePath & "Library/Application Scripts/com.microsoft.Word/" & numberingPreferenceFileName
end numberingPreferencePath

on conversionFontSizesPath()
    set homePath to POSIX path of (path to home folder)
    return homePath & "Library/Application Scripts/com.microsoft.Word/" & conversionFontSizesFileName
end conversionFontSizesPath

on ensureDirectory(targetPath)
    do shell script "/bin/mkdir -p " & quoted form of targetPath & " && /bin/chmod 700 " & quoted form of targetPath
end ensureDirectory

on publishPreparedSessionToResident(sessionId)
    set safeSessionId to my validateSessionId(sessionId as text)
    set sourcePath to my absoluteRuntimePath("OfficeSessions/" & safeSessionId & "/request.json")
    set fileManager to current application's NSFileManager's defaultManager()
    set requestData to current application's NSData's dataWithContentsOfFile:sourcePath
    if requestData is missing value then return false
    set requestSize to requestData's |length|() as integer
    if requestSize < 1 or requestSize > maximumFastOpenRequestBytes then return false

    -- Ensure one actual resident is alive before publishing. This may cold-start
    -- VisualTeX once, but never starts a second process only to forward a URL.
    set residentExecutable to my runningVisualTeXExecutable()
    if residentExecutable is "" then return false

    set markerPath to my fastOpenReadyMarkerPath()
    set inboxRoot to ((current application's NSString's stringWithString:markerPath)'s stringByDeletingLastPathComponent()) as text
    my ensureDirectory(inboxRoot)
    set inboxPath to inboxRoot & "/" & safeSessionId & ".json"
    set acceptedPath to inboxRoot & "/" & safeSessionId & ".accepted"
    try
        do shell script "/bin/rm -f " & quoted form of inboxPath & space & quoted form of acceptedPath
        set writeSucceeded to (requestData's writeToFile:inboxPath atomically:true) as boolean
        if not writeSucceeded then return false
        do shell script "/bin/chmod 600 " & quoted form of inboxPath
    on error
        return false
    end try

    -- A current resident writes the accepted marker only after request and
    -- auxiliary-file validation succeeds. An older resident may consume and
    -- reject the inbox file, so disappearance alone is not enough for success.
    -- Probe immediately for a warm editor, then back off. Keep the full
    -- 400 ms acceptance window and require the same validated marker.
    set waitSeconds to 0.0
    repeat with attemptIndex from 1 to 19
        if waitSeconds > 0 then delay waitSeconds
        if attemptIndex < 6 then set waitSeconds to attemptIndex * 0.005
        if (fileManager's fileExistsAtPath:acceptedPath) as boolean then
            try
                do shell script "/bin/rm -f " & quoted form of acceptedPath
            end try
            return true
        end if
    end repeat
    try
        do shell script "/bin/rm -f " & quoted form of inboxPath & space & quoted form of acceptedPath
    end try
    return false
end publishPreparedSessionToResident

on launchVisualTeXURL(visualTeXURL)
    set safeURL to visualTeXURL as text
    if safeURL does not start with "visualtex://office/open?session=" then error "VisualTeX launch URL is invalid" number 7127
    set executablePath to my runningVisualTeXExecutable()
    set diagnosticPath to my absoluteRuntimePath("Tests/word-launch-diagnostic.txt")
    set diagnosticText to "executable=" & executablePath & linefeed
    try
        do shell script "/bin/test -x " & quoted form of executablePath
        set diagnosticText to diagnosticText & "executableTest=ok" & linefeed
    on error testMessage number testNumber
        set diagnosticText to diagnosticText & "executableTest=fail:" & testNumber & ":" & testMessage & linefeed
        my writeDiagnosticText(diagnosticPath, diagnosticText)
        error "VisualTeX executable is not accessible from Word AppleScriptTask: " & executablePath number 7128
    end try
    try
        set processIds to do shell script "/usr/bin/pgrep -x " & quoted form of "visualtex"
        set diagnosticText to diagnosticText & "pgrep=" & processIds & linefeed
    on error processMessage number processNumber
        set diagnosticText to diagnosticText & "pgrep=fail:" & processNumber & ":" & processMessage & linefeed
    end try
    -- /bin/sh skips a backgrounded command whose redirect target cannot be
    -- opened, yet still exits 0. The diagnostics folder only exists after a
    -- test run, so create it here and fall back to /dev/null if that fails.
    set launchStderrPath to "/dev/null"
    try
        my ensureDirectory(my absoluteRuntimePath("Tests"))
        set launchStderrPath to diagnosticPath & ".stderr"
    end try
    try
        do shell script "/usr/bin/nohup " & quoted form of executablePath & space & quoted form of safeURL & " >/dev/null 2>" & quoted form of launchStderrPath & " &"
        set diagnosticText to diagnosticText & "launchShell=ok" & linefeed
        my writeDiagnosticText(diagnosticPath, diagnosticText)
    on error launchMessage number launchNumber
        set launchStderr to ""
        try
            set launchStderr to do shell script "/bin/cat " & quoted form of launchStderrPath
        end try
        set diagnosticText to diagnosticText & "launchShell=fail:" & launchNumber & ":" & launchMessage & linefeed & "stderr=" & launchStderr & linefeed
        my writeDiagnosticText(diagnosticPath, diagnosticText)
        error "VisualTeX resident URL forwarding failed: " & launchMessage & " [executable=" & executablePath & "; stderr=" & launchStderr & "]" number 7128
    end try
end launchVisualTeXURL

on writeDiagnosticText(targetPath, diagnosticText)
    set diagnosticData to current application's NSString's stringWithString:(diagnosticText as text)
    set writeSucceeded to diagnosticData's writeToFile:targetPath atomically:true encoding:(current application's NSUTF8StringEncoding) |error|:(missing value)
    if not writeSucceeded then return false
    try
        do shell script "/bin/chmod 600 " & quoted form of targetPath
    end try
    return true
end writeDiagnosticText

on runningVisualTeXExecutable()
    set executableSuffix to "/VisualTeX.app/Contents/MacOS/visualtex"

    -- The resident publishes its exact PID and executable path into Word's own
    -- FastOpen heartbeat. Prefer that binding over process enumeration so a
    -- development build and /Applications build can coexist without Office
    -- forwarding the Session to whichever `pgrep` happens to list first.
    set runningExecutable to my readyResidentVisualTeXExecutable(executableSuffix)
    if runningExecutable is not "" then
        set cachedVisualTeXExecutable to runningExecutable
        return runningExecutable
    end if

    if cachedVisualTeXExecutable is not "" then
        if my isRunningVisualTeXExecutable(cachedVisualTeXExecutable, executableSuffix) then return cachedVisualTeXExecutable
        set cachedVisualTeXExecutable to ""
    end if

    -- Compatibility fallback for residents from before the PID/path heartbeat.
    set runningExecutable to my firstRunningVisualTeXExecutable(executableSuffix)
    if runningExecutable is not "" then
        set cachedVisualTeXExecutable to runningExecutable
        return runningExecutable
    end if

    -- Cold launch retains the validated b201fde behavior. A current resident
    -- will publish v2 readiness during this loop; older builds still resolve
    -- through the process-enumeration fallback.
    do shell script "/usr/bin/open -gj -b " & quoted form of "com.visualtex.studio" & " --args --office-background"
    repeat with attemptIndex from 1 to 80
        delay 0.05
        set runningExecutable to my readyResidentVisualTeXExecutable(executableSuffix)
        if runningExecutable is "" then set runningExecutable to my firstRunningVisualTeXExecutable(executableSuffix)
        if runningExecutable is not "" then
            -- A verified v2 heartbeat can finish the cold start early. The
            -- process-only compatibility path still waits the full half second.
            repeat with readyAttempt from 1 to 5
                delay 0.1
                set verifiedExecutable to my readyResidentVisualTeXExecutable(executableSuffix)
                if verifiedExecutable is not "" then exit repeat
            end repeat
            if verifiedExecutable is "" then set verifiedExecutable to my firstRunningVisualTeXExecutable(executableSuffix)
            if verifiedExecutable is not "" then
                set cachedVisualTeXExecutable to verifiedExecutable
                return verifiedExecutable
            end if
        end if
    end repeat
    error "The prewarmed VisualTeX executable is not running" number 7128
end runningVisualTeXExecutable

on readyResidentVisualTeXExecutable(executableSuffix)
    set markerPath to my fastOpenReadyMarkerPath()
    try
        set markerString to current application's NSString's stringWithContentsOfFile:markerPath encoding:(current application's NSUTF8StringEncoding) |error|:(missing value)
        if markerString is missing value then return ""
        set markerText to markerString as text
    on error
        return ""
    end try
    set markerLines to paragraphs of markerText
    if (count of markerLines) < 4 then return ""
    if item 1 of markerLines is not "visualtex-fast-open-ready-v2" then return ""
    set processId to item 3 of markerLines as text
    set candidatePath to item 4 of markerLines as text
    if not my isDecimalProcessId(processId) then return ""
    if candidatePath does not end with executableSuffix then return ""
    try
        set fileManager to current application's NSFileManager's defaultManager()
        if not ((fileManager's isExecutableFileAtPath:candidatePath) as boolean) then return ""
        set actualPath to do shell script "/bin/ps -p " & quoted form of processId & " -o comm="
        if actualPath is candidatePath then return candidatePath
    end try
    return ""
end readyResidentVisualTeXExecutable

on fastOpenReadyMarkerPath()
    set homePath to POSIX path of (path to home folder)
    return homePath & "Library/Containers/com.microsoft.Word/Data/Library/Application Support/VisualTeX/FastOpen/word/resident-ready"
end fastOpenReadyMarkerPath

on isRunningVisualTeXExecutable(candidatePath, executableSuffix)
    if candidatePath is "" or candidatePath does not end with executableSuffix then return false
    set processIds to ""
    try
        do shell script "/bin/test -x " & quoted form of candidatePath
        set processIds to do shell script "/usr/bin/pgrep -x " & quoted form of "visualtex"
    on error
        return false
    end try
    set processIdItems to paragraphs of processIds
    repeat with processIdItem in processIdItems
        set processId to processIdItem as text
        if my isDecimalProcessId(processId) then
            try
                set actualPath to do shell script "/bin/ps -p " & quoted form of processId & " -o comm="
                if actualPath is candidatePath then return true
            end try
        end if
    end repeat
    return false
end isRunningVisualTeXExecutable

on firstRunningVisualTeXExecutable(executableSuffix)
    set processIds to ""
    try
        set processIds to do shell script "/usr/bin/pgrep -x " & quoted form of "visualtex"
    end try
    if processIds is "" then return ""
    set processIdItems to paragraphs of processIds
    repeat with processIdItem in processIdItems
        set processId to processIdItem as text
        if my isDecimalProcessId(processId) then
            try
                set candidatePath to do shell script "/bin/ps -p " & quoted form of processId & " -o comm="
                if candidatePath ends with executableSuffix then
                    do shell script "/bin/test -x " & quoted form of candidatePath
                    return candidatePath
                end if
            end try
        end if
    end repeat
    return ""
end firstRunningVisualTeXExecutable

on isDecimalProcessId(candidate)
    set candidate to candidate as text
    if candidate is "" then return false
    repeat with currentCharacter in characters of candidate
        if "0123456789" does not contain (currentCharacter as text) then return false
    end repeat
    return true
end isDecimalProcessId

on writeEncodedFileAtomically(targetPath, encodedData)
    try
        set parentPath to ((current application's NSString's stringWithString:targetPath)'s stringByDeletingLastPathComponent()) as text
        my ensureDirectory(parentPath)
        set normalizedData to my normalizeBase64Url(encodedData)
        set decodedData to current application's NSData's alloc()'s initWithBase64EncodedString:normalizedData options:0
        if decodedData is missing value then error "VisualTeX file bridge Base64URL payload is invalid" number 7125
        set writeSucceeded to (decodedData's writeToFile:targetPath atomically:true) as boolean
        if not writeSucceeded then error "VisualTeX could not write the local Session request" number 7129
        do shell script "/bin/chmod 600 " & quoted form of targetPath
    on error errorMessage number errorNumber
        error errorMessage number errorNumber
    end try
end writeEncodedFileAtomically

on validateRelativePath(candidate)
    set candidate to candidate as text
    if candidate is "" then error "VisualTeX runtime path is empty" number 7120
    if (count characters of candidate) > maximumRelativePathLength then error "VisualTeX runtime path is too long" number 7121
    if candidate starts with "/" or candidate ends with "/" or candidate is "." or candidate contains ".." or candidate contains "//" then error "VisualTeX runtime path is unsafe" number 7122
    set allowedCharacters to "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789._-/"
    repeat with currentCharacter in characters of candidate
        if allowedCharacters does not contain (currentCharacter as text) then error "VisualTeX runtime path contains an unsupported character" number 7123
    end repeat
    return candidate
end validateRelativePath

on splitPair(value)
    set previousDelimiters to AppleScript's text item delimiters
    set AppleScript's text item delimiters to "|"
    set fields to text items of value
    set AppleScript's text item delimiters to previousDelimiters
    if (count fields) is not 2 then error "VisualTeX file bridge payload is invalid" number 7124
    return {item 1 of fields, item 2 of fields}
end splitPair

on splitTriple(value)
    set previousDelimiters to AppleScript's text item delimiters
    set AppleScript's text item delimiters to "|"
    set fields to text items of value
    set AppleScript's text item delimiters to previousDelimiters
    if (count fields) is not 3 then error "VisualTeX write-and-launch payload is invalid" number 7126
    return {item 1 of fields, item 2 of fields, item 3 of fields}
end splitTriple

on splitQuadruple(value)
    set previousDelimiters to AppleScript's text item delimiters
    set AppleScript's text item delimiters to "|"
    set fields to text items of value
    set AppleScript's text item delimiters to previousDelimiters
    if (count fields) is not 4 then error "VisualTeX formula-restore write-and-launch payload is invalid" number 7127
    return {item 1 of fields, item 2 of fields, item 3 of fields, item 4 of fields}
end splitQuadruple

on normalizeBase64Url(encodedData)
    set normalizedData to my replaceText(encodedData as text, "-", "+")
    set normalizedData to my replaceText(normalizedData, "_", "/")
    set remainderValue to (count characters of normalizedData) mod 4
    if remainderValue is 1 then error "VisualTeX file bridge Base64URL payload is invalid" number 7125
    if remainderValue is 2 then set normalizedData to normalizedData & "=="
    if remainderValue is 3 then set normalizedData to normalizedData & "="
    return normalizedData
end normalizeBase64Url

on replaceText(sourceText, searchText, replacementText)
    set previousDelimiters to AppleScript's text item delimiters
    set AppleScript's text item delimiters to searchText
    set sourceItems to text items of sourceText
    set AppleScript's text item delimiters to replacementText
    set resultText to sourceItems as text
    set AppleScript's text item delimiters to previousDelimiters
    return resultText
end replaceText

on validateSessionId(candidate)
    if (count characters of candidate) is not 36 then error "Invalid VisualTeX Session id" number 7101
    if character 9 of candidate is not "-" or character 14 of candidate is not "-" or character 19 of candidate is not "-" or character 24 of candidate is not "-" then error "Invalid VisualTeX Session id" number 7102
    if character 15 of candidate is not "4" then error "Invalid VisualTeX Session version" number 7103
    if "89ab" does not contain character 20 of candidate then error "Invalid VisualTeX Session variant" number 7104

    set allowedHex to "0123456789abcdef"
    repeat with characterIndex from 1 to 36
        set currentCharacter to character characterIndex of candidate
        if characterIndex is 9 or characterIndex is 14 or characterIndex is 19 or characterIndex is 24 then
            if currentCharacter is not "-" then error "Invalid VisualTeX Session id" number 7105
        else if allowedHex does not contain currentCharacter then
            error "Invalid VisualTeX Session id" number 7106
        end if
    end repeat
    return candidate
end validateSessionId

on validateHostName(candidate)
    set candidate to candidate as text
    if candidate is not expectedHost then error "VisualTeX Office host does not match its Application Script" number 7107
    return candidate
end validateHostName

on monotonicSeconds()
    return (current application's NSProcessInfo's processInfo()'s systemUptime()) as real
end monotonicSeconds

on elapsedMilliseconds(startedAt, finishedAt)
    return (round ((finishedAt - startedAt) * 1000)) as integer
end elapsedMilliseconds

on errorResponse(errorNumber, errorMessage)
    return "error|" & (errorNumber as text) & "|" & my safeError(errorMessage)
end errorResponse

on safeError(value)
    set cleanValue to value as text
    set AppleScript's text item delimiters to {return, linefeed, "|"}
    set cleanItems to text items of cleanValue
    set AppleScript's text item delimiters to " "
    set cleanValue to cleanItems as text
    set AppleScript's text item delimiters to ""
    if (count characters of cleanValue) > 240 then set cleanValue to text 1 thru 240 of cleanValue
    return cleanValue
end safeError
