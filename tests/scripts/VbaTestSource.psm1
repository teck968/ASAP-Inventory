Set-StrictMode -Version Latest

function Get-PreparedTestSources {
    param([Parameter(Mandatory)][hashtable]$Sources, [Parameter(Mandatory)][AllowEmptyString()][string[]]$ExistingSources)
    # Only identifier casing changes. String literals and apostrophe comments
    # remain byte-for-byte intact. The guarded helper still checks exact source.
    $tokens=[regex]::new('"(?:[^"\r\n]|"")*"|''[^\r\n]*|\b[A-Za-z_][A-Za-z_0-9]*\b')
    $spellings=[Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($text in @($ExistingSources)+@($Sources.Values)){
        foreach($token in $tokens.Matches($text)){
            $word=$token.Value
            if($word.StartsWith('"') -or $word.StartsWith("'")){continue}
            if(-not $spellings.ContainsKey($word)){$spellings.Add($word,$word)}
        }
    }
    $prepared=@{}
    foreach($name in $Sources.Keys){
        $prepared[$name]=$tokens.Replace($Sources[$name],[Text.RegularExpressions.MatchEvaluator]{param($token)
            $word=$token.Value
            if($word.StartsWith('"') -or $word.StartsWith("'")){return $word}
            return $spellings[$word]
        }).Replace("`r`n","`n").Replace("`n","`r`n").Trim()
    }
    return $prepared
}
Export-ModuleMember -Function Get-PreparedTestSources
