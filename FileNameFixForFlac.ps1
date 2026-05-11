# ファイル名を「(DiscNo)-(TrackNo) (Title)(拡張子)」に変更する
#   Disc数が1の場合は省略
#   Track総数が100を超える場合に001とするのはできなかった。GetDetailOfに情報がない

# 音楽ファイルのタグ情報
#   cf. https://hosopro.blogspot.com/2017/03/powershellmp3.html

Add-Content -Path .\FileNameFix.log -Encoding UTF8 "ファイル名を変更します　開始時刻：$(Get-Date)`n"

$sh = New-Object -ComObject Shell.Application

# フォルダ一覧を取得
$DirChoice = Read-Host "このフォルダ or フォルダ内の全フォルダ [h / f]" # 実はfじゃなくてもよい
if ($DirChoice -eq "h") {
    $DirList = Get-Item .
} else {
    $DirList = Get-ChildItem -Recurse -Directory
}
Add-Content -Path .\FileNameFix.log -Encoding UTF8 "このフォルダ or フォルダ内の全フォルダ [h / f]: ${DirChoice}"

foreach ($Dir in $DirList) {
    # 名前空間を作る
    $folder = $sh.Namespace($Dir.FullName)
    Write-Host "[Log] ${Dir} の作業を開始します"
    Add-Content -Path .\FileNameFix.log -Encoding UTF8 "[Log] ${Dir} の作業を開始します"

    # フォルダ内のファイルを取得（再帰なし）
    $FileList = Get-ChildItem -LiteralPath $Dir.FullName -File
    foreach ($File in $FileList) {
        $FileName =  $File.Name
        $FileExt = $File.Extension

        # 音楽ファイルのみ対象に
        if (($FileExt -eq '.flac')) {
            $fi = $folder.ParseName($FileName)

            # セットのパートは249といわれているが、250に変わったっぽい？
            $DiscNo = $folder.GetDetailsOf($fi, 250) -split '/' | Select-Object -First 1 # セットのパートは1/2のようなデータ
            # flacはセットのパートに総ディスク数が含まれていないのでffmpegから抽出
            $DiscMax = ffmpeg -hide_banner -i $File.FullName -f ffmetadata -
            foreach ($info in $DiscMax) {
                if ($info.Contains("disctotal")) {
                    $DiscMax = $info -split 'disctotal='# | Select-Object -First 2
                    # なぜかスペースが入って消えない
                    $DiscMax = [string]$DiscMax -replace " ",""
                    break
                }
            }
            $TrackNo = $folder.GetDetailsOf($fi,26).PadLeft(2,"0")
            $Title = $folder.GetDetailsOf($fi, 21)

            # TrackNoが3桁の場合は警告
            if ([int]$TrackNo -ge 100) {
                Write-Host "[警告] Track数が100を超えています　Track数：${TrackNo}　フォルダー：$($Dir.Name)"
                Add-Content -Path .\FileNameFix.log -Encoding UTF8 "[警告] Track数が100を超えています　Track数：${TrackNo}　フォルダー：$($Dir.Name)"
            }

            # ファイル名禁止文字を全角に書き換え
            $forbidden = @('\', '/', ':', '*', '?', '"', '<', '>', '|')
            $forbidden_Zenkaku =@('￥', '／', '：', '＊', '？', '”', '＜', '＞', '｜')
            for ($i = 0; $i -lt $forbidden.Count; $i++) {
                $Title = $Title.Replace($forbidden[$i], $forbidden_Zenkaku[$i])
            }

            # CD枚数によって命名規則変える
            # ファイル名が変更される場合ログ
            if ($DiscMax -eq 1) {
                Rename-Item -LiteralPath $File.FullName -NewName "${TrackNo} ${Title}${FileExt}"

                if ($FileName -ne "${TrackNo} ${Title}${FileExt}") {
                    Write-Host "変更：${TrackNo} ${Title}${FileExt}"
                    Add-Content -Path .\FileNameFix.log -Encoding UTF8 "変更前：${FileName}"
                    Add-Content -Path .\FileNameFix.log -Encoding UTF8 "変更後：${TrackNo} ${Title}${FileExt}"
                }
                
            } else {
                Rename-Item -LiteralPath $File.FullName -NewName "${DiscNo}-${TrackNo} ${Title}${FileExt}"

                if ($FileName -ne "${DiscNo}-${TrackNo} ${Title}${FileExt}") {
                    Write-Host "変更：${DiscNo}-${TrackNo} ${Title}${FileExt}"
                    Add-Content -Path .\FileNameFix.log -Encoding UTF8 "変更前：${FileName}"
                    Add-Content -Path .\FileNameFix.log -Encoding UTF8 "変更後：${DiscNo}-${TrackNo} ${Title}${FileExt}"
                }
            }
        } else {
            # Write-Host "${FileName}は音楽ファイルではありません"
            # Add-Content -Path .\FileNameFix.log -Encoding UTF8 "${FileName}は音楽ファイルではありません"
        }
    }
}

Add-Content -Path .\FileNameFix.log -Encoding UTF8 "`n作業終了`n"
Read-Host "作業終了 PAUSE"