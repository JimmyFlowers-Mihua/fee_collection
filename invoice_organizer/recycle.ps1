$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName Microsoft.VisualBasic
$outcome = foreach ($path in (ConvertFrom-Json -InputObject ([Console]::In.ReadToEnd()))) {
    try {
        # Windows 回收站仅用于可回收的本地固定磁盘，其他卷保留源文件。
        $disk = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($path))
        if ($disk.DriveType -ne [IO.DriveType]::Fixed -or $disk.DriveFormat -ne 'NTFS') {
            throw '目标卷不支持本次回收操作'
        }
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
            $path, [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
            [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin,
            [Microsoft.VisualBasic.FileIO.UICancelOption]::ThrowException
        )
        @{ file = [IO.Path]::GetFileName($path); error = '' }
    }
    catch { @{ file = [IO.Path]::GetFileName($path); error = $_.Exception.Message } }
}
[Console]::WriteLine((ConvertTo-Json -InputObject @($outcome) -Compress))
