Option Explicit

Public Function ProbePublicGitHubAccess() As String
    Dim request As Object, apiStatus As Long, sourceStatus As Long, apiBody As String, sourceBody As String
    On Error GoTo Failed
    Set request = CreateObject("WinHttp.WinHttpRequest.5.1")
    request.SetTimeouts 5000, 5000, 10000, 10000
    request.Open "GET", "https://api.github.com/repos/git-for-windows/git/releases/latest", False
    request.SetRequestHeader "User-Agent", "ASAP-Updater-Feasibility"
    request.SetRequestHeader "Accept", "application/vnd.github+json"
    request.Send
    apiStatus = request.Status: apiBody = request.ResponseText
    If apiStatus <> 200 Or InStr(apiBody, """tag_name""") = 0 Then Err.Raise vbObjectError + 3050, , "Public release metadata unavailable."
    request.Open "GET", "https://raw.githubusercontent.com/github/gitignore/main/Global/Vim.gitignore", False
    request.SetRequestHeader "User-Agent", "ASAP-Updater-Feasibility"
    request.Send
    sourceStatus = request.Status: sourceBody = request.ResponseText
    If sourceStatus <> 200 Or Len(sourceBody) < 10 Or InStr(request.GetResponseHeader("Content-Type"), "text/plain") = 0 Then Err.Raise vbObjectError + 3051, , "Public source response is not a successful text download."
    ProbePublicGitHubAccess = "public-release-api=200|public-source=200|authentication=none"
    Exit Function
Failed:
    ProbePublicGitHubAccess = "REJECTED|" & Err.Description & "|api=" & apiStatus & "|source=" & sourceStatus
End Function
