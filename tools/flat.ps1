$sp="C:\Users\user\AppData\Local\Temp\claude\s\759818144030\scratchpad\pbix\Report\definition\pages"
$order=@("e16ddc885abbd1215950","1dcf645ae08ace794337","cf92ce31b7eb2df63386","1a1dec2a4d91d392cde5")
function Val($e){
  if($null -eq $e){return ''}
  $j = $e | ConvertTo-Json -Depth 30 -Compress
  if($j -match '"Literal":\{"Value":"([^"]*)"\}'){ return $matches[1] }
  if($j -match '"ThemeDataColor":\{"ColorId":(\d+),"Percent":([-\d\.E]+)\}'){ return "Theme$($matches[1])($($matches[2]))" }
  if($j.Length -gt 120){ return $j.Substring(0,120)+'...' }
  return $j
}
$out=@()
foreach($p in $order){
  $pj=Get-Content "$sp\$p\page.json" -Raw -Encoding UTF8 | ConvertFrom-Json
  $out += "################ PAGE $($pj.displayName)"
  $vis = Get-ChildItem "$sp\$p\visuals" -Recurse -Filter visual.json | %{ $r=Get-Content $_.FullName -Raw -Encoding UTF8; [pscustomobject]@{j=($r|ConvertFrom-Json)} } | sort {$_.j.position.y},{$_.j.position.x}
  foreach($v in $vis){
    $j=$v.j; $pos=$j.position
    $out += "=== $($j.visual.visualType)  x=$([int]$pos.x) y=$([int]$pos.y) w=$([int]$pos.width) h=$([int]$pos.height)"
    if($j.visual.query){ foreach($w in $j.visual.query.queryState.PSObject.Properties){ $out += "  [field] $($w.Name): " + (($w.Value.projections | %{ $n=$_.queryRef; if($_.displayName){$n+=" as "+$_.displayName}; $n }) -join ', ') } }
    foreach($grp in @('objects','visualContainerObjects')){
      $o = if($grp -eq 'objects'){$j.visual.objects}else{$j.visual.visualContainerObjects}
      if(-not $o){continue}
      foreach($k in $o.PSObject.Properties){
        foreach($inst in $k.Value){
          $sel=''; if($inst.selector){ $sel=' {'+(($inst.selector|ConvertTo-Json -Depth 20 -Compress) -replace '.*"(Property|metadata|id)":"([^"]+)".*','$2')+'}' }
          if($inst.properties){
            $props = foreach($pp in $inst.properties.PSObject.Properties){
              $val = $pp.Value
              if($val.solid){ $val=$val.solid.color.expr } elseif($val.expr){ $val=$val.expr }
              "$($pp.Name)=$(Val $val)"
            }
            if($k.Name -eq 'general' -and ($props -join '').Length -gt 300){ $props = ($props -join '; ').Substring(0,300) }
            $out += "  $($k.Name)$sel : " + ($props -join '; ')
          }
        }
      }
    }
  }
}
$out | Out-File "C:\Users\user\AppData\Local\Temp\claude\s\759818144030\scratchpad\format_dump.txt" -Encoding utf8
"lines: $($out.Count)"
