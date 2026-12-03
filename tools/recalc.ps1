# Excel COMでブックを開き、全再計算して保存する。引数: xlsxの絶対パス
# openpyxlは数式のキャッシュ値を書かないため、値を読む前にこのスクリプトを通す。
param([Parameter(Mandatory = $true)][string]$Path)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $book = $excel.Workbooks.Open($Path)
    $excel.CalculateFull()
    # 保存時に作成者名・最終更新者名などの個人情報をファイルに残さない
    $book.RemovePersonalInformation = $true
    $book.Save()
    $book.Close($false)
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
