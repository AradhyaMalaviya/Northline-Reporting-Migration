param([int]$Port)
$ErrorActionPreference='Stop'
Set-Location (Split-Path $PSScriptRoot)
if(!$Port){throw 'Supply the local Power BI Desktop model port.'}
$d=Split-Path (Get-Process PBIDesktop | Select-Object -First 1).Path
$a=[Reflection.Assembly]::LoadFrom("$d\Microsoft.PowerBI.AdomdClient.dll")
$c=[Activator]::CreateInstance($a.GetType('Microsoft.AnalysisServices.AdomdClient.AdomdConnection'))
$c.ConnectionString="Data Source=localhost:$Port"
$c.Open()
function Read-NorthlineQuery([string]$Dax){
    $cmd=$c.CreateCommand()
    $cmd.CommandText=$Dax
    $r=$cmd.ExecuteReader()
    try{
        while($r.Read()){
            $row=[ordered]@{}
            for($j=0;$j -lt $r.FieldCount;$j++){
                $name=$r.GetName($j).Trim('[',']')
                $val=$r.GetValue($j)
                $row[$name]=if($val -is [DBNull]){''}elseif($val -is [double]){$val.ToString('R',[cultureinfo]::InvariantCulture)}else{$val}
            }
            [pscustomobject]$row
        }
    }finally{$r.Close()}
}
try{
    $filter=Read-NorthlineQuery @'
EVALUATE ROW("Sales", COUNTROWS(Sales), "Customers", COUNTROWS(Customer),
"Products", COUNTROWS(Product), "Periods", COUNTROWS('Period'),
"North", CALCULATE([Revenue], Customer[Region]="North"),
"Seating", CALCULATE([Profit], Product[Category]="Seating"))
'@
    $filter | Format-List
    if($filter.Sales -ne 2934 -or $filter.Customers -ne 160 -or $filter.Products -ne 4 -or $filter.Periods -ne 24 -or $filter.North -ne 2927193 -or $filter.Seating -ne 1063040){throw 'Northline filter or count mismatch'}
    $rows=Read-NorthlineQuery (Get-Content bi/Reconcile.dax -Raw)
    if($rows.Count -ne 24){throw 'Expected 24 months'}
    $rows | Export-Csv checks/Desktop.csv -NoTypeInformation -Encoding UTF8
    $filter | Export-Csv checks/DesktopFilters.csv -NoTypeInformation -Encoding UTF8
}finally{$c.Close()}
python src/verify.py checks/Desktop.csv
if($LASTEXITCODE){throw 'Desktop comparison failed'}
