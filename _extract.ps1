
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead("D:\Last Project\OltalamaEposta_Saglamlik_2209A_Oneri.docx")
$e = $z.GetEntry("word/document.xml")
$sr = New-Object IO.StreamReader($e.Open())
$x = $sr.ReadToEnd()
$sr.Close(); $z.Dispose()
$plain = [regex]::Replace($x, "<[^>]+>", " ")
$plain = [System.Net.WebUtility]::HtmlDecode($plain)
Set-Content -Path "D:\Last Project\_doc_extract.txt" -Value $plain -Encoding UTF8
