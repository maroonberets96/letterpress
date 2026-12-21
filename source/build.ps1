# Builds "Letterpress.html" from letter-writer.src.html by embedding logos
# and an optional tenant list, so staff get a single file that works offline.
# Tenant list: the newest .xlsx export in this folder (columns Tenant Key, Tenant Name,
# Property Key, Address, Tenancy Type Description). Balances are not copied into the page.
# Logos: place brand_logo_dark.png and brand_logo_white.png in source\branding (or pass -BrandDir).
# If no logo files are present, clean placeholder SVG wordmarks are embedded automatically.
# To run: right-click > Run with PowerShell.
param(
    [string]$BrandDir = (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'branding')
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

function Get-LogoDataUri([string]$filePath, [string]$fillHex) {
    if (Test-Path -LiteralPath $filePath) {
        $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($filePath))
        return "data:image/png;base64,$b64"
    }
    $svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 220 36'><rect x='0' y='4' width='28' height='28' rx='7' fill='#c9621f'/><path d='M8 23V13h3.2v7.2H18V23H8z' fill='#ffffff'/><text x='38' y='24' font-family='Arial,Helvetica,sans-serif' font-size='18' font-weight='700' fill='$fillHex'>Oakridge Housing</text></svg>"
    $b64 = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($svg))
    return "data:image/svg+xml;base64,$b64"
}

$logoDark  = Get-LogoDataUri (Join-Path $BrandDir 'brand_logo_dark.png')  '#1d1d1f'
$logoWhite = Get-LogoDataUri (Join-Path $BrandDir 'brand_logo_white.png') '#f5f5f7'

Add-Type -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;

// Minimal .xlsx reader: first worksheet, returns rows of cell strings by column.
public static class LpXlsx
{
    static string ReadEntry(ZipArchive z, string name)
    {
        var e = z.GetEntry(name);
        if (e == null) return null;
        using (var r = new StreamReader(e.Open())) return r.ReadToEnd();
    }
    static string Unescape(string s)
    {
        return s.Replace("&lt;", "<").Replace("&gt;", ">").Replace("&quot;", "\"").Replace("&apos;", "'").Replace("&amp;", "&");
    }
    static int ColIndex(string col)
    {
        int n = 0;
        foreach (char c in col) n = n * 26 + (c - 'A' + 1);
        return n - 1;
    }
    public static List<string[]> Read(string path)
    {
        // copy first so an open Excel lock doesn't block the read
        string tmp = Path.GetTempFileName();
        File.Copy(path, tmp, true);
        var rows = new List<string[]>();
        using (var z = ZipFile.OpenRead(tmp))
        {
            var strings = new List<string>();
            string ss = ReadEntry(z, "xl/sharedStrings.xml");
            if (ss != null)
                foreach (Match si in Regex.Matches(ss, @"<si>([\s\S]*?)</si>"))
                    strings.Add(Unescape(string.Concat(Regex.Matches(si.Groups[1].Value, @"<t[^>]*>([^<]*)</t>").Cast<Match>().Select(m => m.Groups[1].Value))));
            string sheet = ReadEntry(z, "xl/worksheets/sheet1.xml");
            foreach (Match row in Regex.Matches(sheet, @"<row[^>]*>([\s\S]*?)</row>"))
            {
                var cells = new Dictionary<int, string>();
                foreach (Match c in Regex.Matches(row.Groups[1].Value, @"<c r=""([A-Z]+)\d+""([^>]*?)(?:/>|>([\s\S]*?)</c>)"))
                {
                    string attr = c.Groups[2].Value, inner = c.Groups[3].Value;
                    string v = Regex.Match(inner, @"<v>([^<]*)</v>").Groups[1].Value;
                    int si;
                    if (attr.Contains("t=\"s\"")) v = int.TryParse(v.Trim(), out si) && si < strings.Count ? strings[si] : "";
                    else if (attr.Contains("t=\"inlineStr\"")) v = Unescape(Regex.Match(inner, @"<t[^>]*>([^<]*)</t>").Groups[1].Value);
                    else v = Unescape(v);
                    cells[ColIndex(c.Groups[1].Value)] = v;
                }
                int max = cells.Count == 0 ? 0 : cells.Keys.Max() + 1;
                var arr = new string[max];
                foreach (var kv in cells) arr[kv.Key] = kv.Value ?? "";
                rows.Add(arr);
            }
        }
        File.Delete(tmp);
        return rows;
    }
}
'@

$tenants = @()
$xlsx = Get-ChildItem -LiteralPath $here -Filter *.xlsx | Where-Object { $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if ($xlsx) {
    $rows = [LpXlsx]::Read($xlsx.FullName)
    $head = @($rows[0] | ForEach-Object { "$_".Trim().ToLower() })
    $col = @{ k = [array]::IndexOf($head, 'tenant key'); n = [array]::IndexOf($head, 'tenant name'); p = [array]::IndexOf($head, 'property key'); a = [array]::IndexOf($head, 'address'); t = [array]::IndexOf($head, 'tenancy type description') }
    if ($col.n -lt 0 -or $col.a -lt 0) { throw "$($xlsx.Name) needs 'Tenant Name' and 'Address' columns." }
    foreach ($r in ($rows | Select-Object -Skip 1)) {
        $cell = { param($i) if ($i -ge 0 -and $i -lt $r.Count -and $r[$i]) { "$($r[$i])".Trim() } else { '' } }
        $t = [ordered]@{ k = (& $cell $col.k); n = (& $cell $col.n); p = (& $cell $col.p); a = (& $cell $col.a); t = (& $cell $col.t) }
        # skips the totals row at the bottom of the export
        if ($t.n -and $t.a) { $tenants += New-Object PSObject -Property $t }
    }
    $tenants = @($tenants | Sort-Object n)
}
$json = if ($tenants.Count) { ConvertTo-Json -InputObject $tenants -Compress } else { '[]' }
$json = $json.Replace('</', '<\/')

$src = [IO.File]::ReadAllText((Join-Path $here 'letter-writer.src.html'))
$out = $src.Replace('LOGO_WHITE_DATA_URI', $logoWhite).Replace('LOGO_DATA_URI', $logoDark)
$out = [regex]::Replace($out, '/\*TENANTS\*/[\s\S]*?/\*END\*/', { param($m) $json })
[IO.File]::WriteAllText((Join-Path $here '..\Letterpress.html'), $out, (New-Object Text.UTF8Encoding $false))
if ($xlsx) { Write-Host "Built Letterpress.html with $($tenants.Count) tenants from $($xlsx.Name)" }
else { Write-Host 'Built Letterpress.html (no tenant list found, so the tenant search is hidden)' }
