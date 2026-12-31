#Requires -Version 5.1
<#
.SYNOPSIS
  Build the two standard charts (收入图表 / 经营利润图表) from sheet '图表数据'.
.DESCRIPTION
  '图表数据' layout (from row 2):
    A 季度(21Q1) | B 收入 | C 收入同比 | D 收入环比 | E 经营利润 | F 经营利润率
  Optional annual block in H:K (年度, 收入合计, 收入同比, 经营利润合计, 经营利润率);
  if absent, the script computes it from the quarter rows.
  Charts are native ChartObjects + shapes; OOXML anchors are patched after save.
.EXAMPLE
  powershell -STA -File build_charts_excel.ps1 -Path book.xlsx
#>
param(
 [Parameter(Mandatory=$true)][string]$Path,
 [string]$DataSheet='图表数据',
 [switch]$NoExport
)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$blue=13998939;$navy=12417200;$gray=6968388;$red=5921505;$orange=3243237;$purple=7352480;$black=0

function Inv($v){return ([double]$v).ToString('R',[Globalization.CultureInfo]::InvariantCulture)}
function Pct($v){if($null -eq $v -or [string]$v -eq ''){return 'N/A'};$d=[double]$v;if($d -ge 0){return ('+'+$d.ToString('0.0%'))}else{return $d.ToString('0.0%')}}

$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false;$excel.DisplayAlerts=$false
try{
 $book=$excel.Workbooks.Open($Path)
 $h=$book.Worksheets.Item($DataSheet)
 # read rows
 $labels=@();$revs=@();$yoy=@();$ops=@();$margins=@()
 $r=2
 while($true){
  $lab=[string]$h.Cells.Item($r,1).Value2
  if($lab -eq ''){break}
  $labels+=$lab
  $revs+=[double]$h.Cells.Item($r,2).Value2
  $y=[string]$h.Cells.Item($r,3).Value2
  if($y -eq '' -or $y -eq 'N/A'){$yoy+=,$null}else{$yoy+=[double]$h.Cells.Item($r,3).Value2}
  $o=$h.Cells.Item($r,5).Value2
  if($null -eq $o -or [string]$o -eq ''){$ops+=,$null}else{$ops+=[double]$o}
  $m=$h.Cells.Item($r,6).Value2
  if($null -eq $m -or [string]$m -eq ''){$margins+=,$null}else{$margins+=[double]$m}
  $r++
 }
 $n=$labels.Count
 if($n -lt 4){throw '图表数据 至少需要 4 个季度'}
 # fiscal-year groups: consecutive quarters with same two-digit year prefix
 function YearOf($lab){if($lab -match '^(\d{2})Q'){return $Matches[1]};if($lab -match 'FY(\d{2})'){return $Matches[1]};return $lab}
 $groups=@()
 $i=0
 while($i -lt $n){
  $yr=YearOf $labels[$i]
  $j=$i
  while($j+1 -lt $n -and (YearOf $labels[$j+1]) -eq $yr){$j++}
  $groups+=@{start=$i;count=$j-$i+1;year=$yr}
  $i=$j+1
 }
 # annual totals (complete years only)
 $fyTotal=@{};$fyOp=@{};$fyGrowth=@{}
 foreach($g in $groups){
  if($g.count -ne 4){continue}
  $s=0.0;$o=0.0
  for($k=0;$k -lt 4;$k++){$s+=$revs[$g.start+$k];$o+=$ops[$g.start+$k]}
  $fyTotal[$g.year]=$s;$fyOp[$g.year]=$o
 }
 $years=@($groups|Where-Object {$_.count -eq 4}|ForEach-Object {$_.year})
 for($k=1;$k -lt $years.Count;$k++){$fyGrowth[$years[$k]]=$fyTotal[$years[$k]]/$fyTotal[$years[$k-1]]-1}

 foreach($name in @('收入图表','经营利润图表')){
  if($book.Worksheets.Count -gt 0){
   $found=$null
   foreach($ws in $book.Worksheets){if($ws.Name -eq $name){$found=$ws}}
   if(!$found){$ws=$book.Worksheets.Add()}
   else{$ws=$found}
   $ws.Name=$name
   $ws.ChartObjects()|ForEach-Object {$_.Delete()}
  }
 }
 $v1=$book.Worksheets.Item('收入图表')
 $v2=$book.Worksheets.Item('经营利润图表')

 # ================= Chart 1: revenue =================
 $co=$v1.ChartObjects().Add(8,8,2600,937);$co.Name='收入趋势_'+$labels[0]+'至'+$labels[$n-1]
 $chart=$co.Chart
 $chart.ChartType=51;$chart.HasLegend=$false;$chart.HasTitle=$false;$chart.PlotVisibleOnly=$false
 $chart.ChartArea.Format.Fill.ForeColor.RGB=16777215;$chart.ChartArea.Format.Line.Visible=0
 $chart.PlotArea.Format.Fill.ForeColor.RGB=16777215;$chart.PlotArea.Format.Line.Visible=0
 $bars=$chart.SeriesCollection().NewSeries();$bars.Name='收入(百万美元)'
 $bars.Values=$h.Range("B2:B$($n+1)");$bars.XValues=$h.Range("A2:A$($n+1)")
 $bars.Format.Fill.ForeColor.RGB=$blue;$bars.Format.Line.Visible=0
 $bars.ApplyDataLabels()|Out-Null
 $bars.DataLabels().Position=2
 for($i=1;$i -le $n;$i++){
  $txt=$revs[$i-1].ToString('#,##0')+"`n"+(Pct $yoy[$i-1])
  try{$bars.Points().Item($i).DataLabel.Text=$txt}catch{}
 }
 $bars.DataLabels().Font.Name='Arial';$bars.DataLabels().Font.Size=15;$bars.DataLabels().Font.Color=0
 try{$chart.ChartGroups(1).GapWidth=45}catch{}
 $x=$chart.Axes(1,1)
 $x.TickLabelPosition=-4134;$x.MajorTickMark=-4142;$x.MinorTickMark=-4142
 try{$x.TickLabelSpacing=1;$x.TickMarkSpacing=1}catch{}
 $x.Format.Line.ForeColor.RGB=0;$x.Format.Line.Weight=1.4
 $x.TickLabels.Font.Name='Arial';$x.TickLabels.Font.Size=12
 try{$x.TickLabels.Orientation=0}catch{}
 $ymax=[Math]::Ceiling((($revs|Measure-Object -Maximum).Maximum*1.12)/5000)*5000
 $y=$chart.Axes(2,1);$y.MinimumScale=0;$y.MaximumScale=$ymax
 $y.HasMajorGridlines=$false;$y.TickLabelPosition=-4142;$y.MajorTickMark=-4142;$y.MinorTickMark=-4142;$y.Format.Line.Visible=0
 $script:g1=New-Object Collections.ArrayList;$script:cur=$script:g1;$script:chart=$chart
 function AddLine($x1,$y1,$x2,$y2,$color,$weight,$arrow=0,$dash=1){
  $s=$script:chart.Shapes.AddLine([single]$x1,[single]$y1,[single]$x2,[single]$y2)
  $s.Line.ForeColor.RGB=[int]$color;$s.Line.Weight=[single]$weight
  if($dash -ne 1){$s.Line.DashStyle=[int]$dash}
  if($arrow){$s.Line.EndArrowheadStyle=[int]$arrow;$s.Line.EndArrowheadLength=3;$s.Line.EndArrowheadWidth=3}
  [void]$script:cur.Add(@{kind='line';x=$([Math]::Min($x1,$x2));y=$([Math]::Min($y1,$y2));w=$([Math]::Abs($x2-$x1));h=$([Math]::Abs($y2-$y1));flipV=($y2 -lt $y1);flipH=($x2 -lt $x1)})
 }
 function AddText($text,$x,$y,$w,$hh,$size,$bold=$false,$shape=0,$stroke=0,$fill=-1,$align=-4108,$fontcolor=0){
  if($shape){$s=$script:chart.Shapes.AddShape($shape,[single]$x,[single]$y,[single]$w,[single]$hh)}else{$s=$script:chart.Shapes.AddTextbox(1,[single]$x,[single]$y,[single]$w,[single]$hh)}
  if($fill -ge 0){$s.Fill.ForeColor.RGB=[int]$fill;$s.Fill.Visible=-1}else{$s.Fill.Visible=0}
  if($stroke){$s.Line.ForeColor.RGB=[int]$stroke;$s.Line.Weight=1.5;$s.Line.Visible=-1}else{$s.Line.Visible=0}
  $s.TextFrame.Characters().Text=$text
  $s.TextFrame.Characters().Font.Name='Arial';$s.TextFrame.Characters().Font.Size=[single]$size
  $s.TextFrame.Characters().Font.Color=[int]$fontcolor;$s.TextFrame.Characters().Font.Bold=[bool]$bold
  if($align -eq -4131){$s.TextFrame.HorizontalAlignment=-4131}elseif($align -eq -4152){$s.TextFrame.HorizontalAlignment=-4152}else{$s.TextFrame.HorizontalAlignment=-4108}
  $s.TextFrame.VerticalAlignment=-4108
  $s.TextFrame.MarginLeft=2;$s.TextFrame.MarginRight=2;$s.TextFrame.MarginTop=1;$s.TextFrame.MarginBottom=1
  [void]$script:cur.Add(@{kind='shape';x=$x;y=$y;w=$w;h=$hh})
 }
 $left=70.0;$top=250.0;$width=2490.0;$height=545.0;$base=$top+$height;$step=$width/$n
 function BarTop($v){return ($base-$height*$v/$ymax)}
 AddText '' 62 18 26 19 1 $false 1 0 $blue
 AddText '收入(百万美元)' 100 8 360 40 20 $false 0 0 -1 -4131
 $full=@($groups|Where-Object {$_.count -eq 4})
 # separators at year boundaries
 for($k=1;$k -lt $groups.Count;$k++){AddLine ($left+$groups[$k].start*$step) 60 ($left+$groups[$k].start*$step) ($base-2) $orange 1.3 0 4}
 # brackets (complete years + partial year)
 foreach($g in $groups){
  $s=$g.start;$c=$g.count
  $xa=$left+$s*$step+14;$xb=$left+($s+$c)*$step-14;$by=242.0
  AddLine $xa ((BarTop $revs[$s])-11) $xa $by $blue 4.0
  AddLine $xa $by $xb $by $blue 4.0
  AddLine $xb $by $xb ((BarTop $revs[$s+$c-1])-9) $blue 4.0 3
 }
 # annual boxes + growth arrows
 $boxes=@();$gi=0
 foreach($g in $full){
  $cx=$left+($g.start+2)*$step;$bw=200.0;$bh=46.0;$by2=172.0-$gi*16.0
  AddText ($fyTotal[$g.year].ToString('#,##0')) ($cx-$bw/2) $by2 $bw $bh 18.5 $true 5 $navy 16777215
  $boxes+=@{cx=$cx;y=$by2;w=$bw;h=$bh;year=$g.year};$gi++
 }
 for($k=1;$k -lt $boxes.Count;$k++){
  $p=$boxes[$k-1];$q=$boxes[$k]
  AddLine ($p.cx+$p.w/2) ($p.y+$p.h/2) ($q.cx-$q.w/2) ($q.y+$q.h/2) $black 3.0 3
  $gr=$fyGrowth[$q.year];$mid=(($p.cx+$q.cx)/2)
  AddText ('+'+$gr.ToString('0.0%')) ($mid-70) (($p.y+$q.y)/2-37) 140 34 17 $true 9 $purple 16777215
 }
 # latest quarter orange callout
 $lx=$left+($n-0.5)*$step+48;$ox=$lx-198
 AddLine ($ox+64) 178 $lx 178 $orange 2.0
 AddLine $lx 178 $lx ((BarTop $revs[$n-1])+3) $orange 2.0 3
 $ly= $yoy[$n-1]
 AddText (Pct $ly) ($ox-14) 161 140 36 17 $true 9 $orange 16777215

 # ================= Chart 2: operating profit + margin =================
 $co2=$v2.ChartObjects().Add(8,8,2600,839);$co2.Name='经营利润及利润率_'+$labels[0]+'至'+$labels[$n-1]
 $chart2=$co2.Chart
 $chart2.ChartType=51;$chart2.HasLegend=$false;$chart2.HasTitle=$false;$chart2.PlotVisibleOnly=$false
 $chart2.ChartArea.Format.Fill.ForeColor.RGB=16777215;$chart2.ChartArea.Format.Line.Visible=0
 $chart2.PlotArea.Format.Fill.ForeColor.RGB=16777215;$chart2.PlotArea.Format.Line.Visible=0
 $bars2=$chart2.SeriesCollection().NewSeries();$bars2.Name='经营利润（百万美元）'
 $bars2.Values=$h.Range("E2:E$($n+1)");$bars2.XValues=$h.Range("A2:A$($n+1)")
 $bars2.Format.Fill.ForeColor.RGB=$blue;$bars2.Format.Line.Visible=0
 $bars2.ApplyDataLabels()|Out-Null;$bars2.DataLabels().Position=2
 $bars2.DataLabels().NumberFormat='#,##0'
 $bars2.DataLabels().Font.Name='Arial';$bars2.DataLabels().Font.Size=11.5;$bars2.DataLabels().Font.Color=0
 $ln=$chart2.SeriesCollection().NewSeries();$ln.Name='经营利润率'
 $ln.Values=$h.Range("F2:F$($n+1)");$ln.XValues=$h.Range("A2:A$($n+1)")
 $ln.ChartType=4;$ln.AxisGroup=2;$ln.Format.Line.ForeColor.RGB=$gray;$ln.Format.Line.Weight=3.2;$ln.MarkerStyle=-4142
 $ln.ApplyDataLabels()|Out-Null;$ln.DataLabels().Position=0;$ln.DataLabels().NumberFormat='0.0%'
 $ln.DataLabels().Font.Name='Arial';$ln.DataLabels().Font.Size=10;$ln.DataLabels().Font.Color=0
 try{$chart2.ChartGroups(1).GapWidth=45}catch{}
 $xa2=$chart2.Axes(1,1);$xa2.TickLabelPosition=-4134;$xa2.MajorTickMark=-4142;$xa2.MinorTickMark=-4142
 try{$xa2.TickLabelSpacing=1;$xa2.TickMarkSpacing=1}catch{}
 $xa2.Format.Line.ForeColor.RGB=0;$xa2.Format.Line.Weight=1.3
 $xa2.TickLabels.Font.Name='Arial';$xa2.TickLabels.Font.Size=11
 try{$xa2.TickLabels.Orientation=0}catch{}
 $maxOp=($ops|Where-Object {$_ -ne $null}|Measure-Object -Maximum).Maximum
 $minOp=($ops|Where-Object {$_ -ne $null}|Measure-Object -Minimum).Minimum
 $ymax2=[Math]::Ceiling(($maxOp*1.15)/5000)*5000;$ymin2=0
 if($minOp -lt 0){$ymin2=-[Math]::Ceiling(([Math]::Abs($minOp)*1.15)/5000)*5000}
 $unit=[Math]::Ceiling(($ymax2-$ymin2)/9/1000)*1000; $ya=$chart2.Axes(2,1);$ya.MinimumScale=$ymin2;$ya.MaximumScale=$ymin2+$unit*[Math]::Ceiling(($ymax2-$ymin2)/$unit);$ya.MajorUnit=$unit
 $ya.CrossesAt=0;$ya.HasMajorGridlines=$false;$ya.TickLabels.NumberFormat='#,##0'
 $ya.TickLabels.Font.Name='Arial';$ya.TickLabels.Font.Size=12
 $ya.Format.Line.ForeColor.RGB=0;$ya.Format.Line.Weight=1.2
 $yb=$chart2.Axes(2,2);$yb.MinimumScale=-0.2;$yb.MaximumScale=0.6;$yb.MajorUnit=0.1
 $yb.HasMajorGridlines=$false;$yb.TickLabels.NumberFormat='0%'
 $yb.TickLabels.Font.Name='Arial';$yb.TickLabels.Font.Size=12
 $yb.Format.Line.ForeColor.RGB=0;$yb.Format.Line.Weight=1.2
 try{$chart2.Axes(1,2).TickLabelPosition=-4142}catch{}
 $script:g2=New-Object Collections.ArrayList;$script:cur=$script:g2;$script:chart=$chart2
 $L2=105.0;$T2=132.0;$W2=2345.0;$H2=518.0;$S2=$W2/$n
 $b2=@();$gi=0
 foreach($g in $full){
  $cx=$L2+($g.start+2)*$S2;$mg=$fyOp[$g.year]/$fyTotal[$g.year]
  $txt='OP: '+$fyOp[$g.year].ToString('#,##0')+"`nOP%: "+$mg.ToString('0.0%')
  $bw=330.0;$bh=72.0;$by=14.0
  AddText $txt ($cx-$bw/2) $by $bw $bh 15 $true 5 $navy 16777215
  $b2+=@{cx=$cx;y=$by;w=$bw;h=$bh};$gi++
 }
 foreach($g in $groups){if($g.start -gt 0){AddLine ($L2+$g.start*$S2) 122 ($L2+$g.start*$S2) 654 $red 1.1 0 4}}
 AddLine 120 722 176 722 $gray 3.2
 AddText '经营利润率' 188 704 220 36 17 $false 0 0 -1 -4131
 AddText '' 430 710 28 21 1 $false 1 0 $blue
 AddText '经营利润（百万美元）' 466 700 460 40 17 $false 0 0 -1 -4131

 $v1.Activate();$excel.ActiveWindow.DisplayGridlines=$false;$excel.ActiveWindow.Zoom=45
 $v1.Range('A1').Select()
 $book.Save()
 $excel.Calculate()
 $book.Save()
 $state=@{g1=$script:g1;g2=$script:g2}
 $book.Close($false)
}catch{
 try{$excel.Quit()}catch{}
 throw
}
# ---------- OOXML patch ----------
$zip=[IO.Compression.ZipFile]::Open($Path,[IO.Compression.ZipArchiveMode]::Update)
try{
 function LoadXml($name){$r=New-Object IO.StreamReader($zip.GetEntry($name).Open());$d=New-Object Xml.XmlDocument;$d.LoadXml($r.ReadToEnd());$r.Close();return ,$d}
 function SaveXml($name,$doc){$zip.GetEntry($name).Delete();$e=$zip.CreateEntry($name);$w=New-Object IO.StreamWriter($e.Open(),(New-Object Text.UTF8Encoding($false)));$w.Write($doc.OuterXml);$w.Close()}
 $geo=@{
  rev=@{w=2600.0;h=937.0;left=70.0;top=250.0;width=2490.0;height=545.0}
  op=@{w=2600.0;h=839.0;left=105.0;top=132.0;width=2345.0;height=518.0}
 }
 foreach($cn in @('chart1','chart2')){
  $name='xl/charts/'+$cn+'.xml';if(!$zip.GetEntry($name)){continue}
  $doc=LoadXml $name
  $ns=New-Object Xml.XmlNamespaceManager($doc.NameTable)
  $ns.AddNamespace('c','http://schemas.openxmlformats.org/drawingml/2006/chart');$ns.AddNamespace('a','http://schemas.openxmlformats.org/drawingml/2006/main')
  $isRev=$doc.OuterXml.Contains('收入(百万美元)');$g=$(if($isRev){$geo.rev}else{$geo.op})
  $layout=$doc.SelectSingleNode('//c:plotArea/c:layout',$ns)
  if(!$layout){$layout=$doc.CreateElement('c','layout',$ns.LookupNamespace('c'));[void]$doc.SelectSingleNode('//c:plotArea',$ns).PrependChild($layout)}
  $layout.InnerXml=('<c:manualLayout xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="factor"/><c:hMode val="factor"/><c:x val="{0}"/><c:y val="{1}"/><c:w val="{2}"/><c:h val="{3}"/></c:manualLayout>' -f ($g.left/$g.w).ToString('R',[Globalization.CultureInfo]::InvariantCulture),($g.top/$g.h).ToString('R',[Globalization.CultureInfo]::InvariantCulture),($g.width/$g.w).ToString('R',[Globalization.CultureInfo]::InvariantCulture),($g.height/$g.h).ToString('R',[Globalization.CultureInfo]::InvariantCulture))
  $body=$doc.SelectSingleNode('//c:catAx/c:txPr/a:bodyPr',$ns);if($body){$body.SetAttribute('rot','0')}
  $pv=$doc.SelectSingleNode('//c:plotVisOnly',$ns);if($pv){$pv.SetAttribute('val','0')}
  SaveXml $name $doc
 }
 $drawings=@($zip.Entries|Where-Object {$_.FullName -match '^xl/drawings/drawing\d+\.xml$'}|Sort-Object FullName)
 $pending=New-Object Collections.ArrayList
 foreach($l in @($state.g1,$state.g2)){[void]$pending.Add($l)}
 foreach($de in $drawings){
  $name=$de.FullName;$doc=LoadXml $name
  $ns=New-Object Xml.XmlNamespaceManager($doc.NameTable)
  $ns.AddNamespace('cdr','http://schemas.openxmlformats.org/drawingml/2006/chartDrawing');$ns.AddNamespace('a','http://schemas.openxmlformats.org/drawingml/2006/main')
  $anchors=$doc.SelectNodes('//cdr:relSizeAnchor',$ns);if($anchors.Count -eq 0){continue}
  $found=$null;foreach($l in $pending){if($l.Count -eq $anchors.Count){$found=$l;break}}
  if($null -eq $found){throw ('No geometry list matches '+$name+' anchors='+$anchors.Count)}
  [void]$pending.Remove($found)
  $cw=2600.0;$ch=937.0;if([object]::ReferenceEquals($found,$state.g2)){$ch=839.0}
  for($i=0;$i -lt $anchors.Count;$i++){
   $a=$anchors[$i];$g=$found[$i]
   foreach($tag in @('to','from')){
    $nd=$a.SelectSingleNode("cdr:$tag",$ns)
    if(!$nd){$nd=$doc.CreateElement('cdr',$tag,$ns.LookupNamespace('cdr'));foreach($axis in @('x','y')){[void]$nd.AppendChild($doc.CreateElement('cdr',$axis,$ns.LookupNamespace('cdr')))};[void]$a.PrependChild($nd)}
    $vx=$g.x/$cw;$vy=$g.y/$ch;if($tag -eq 'to'){$vx=($g.x+$g.w)/$cw;$vy=($g.y+$g.h)/$ch}
    $nd.SelectSingleNode('cdr:x',$ns).InnerText=$vx.ToString('R',[Globalization.CultureInfo]::InvariantCulture)
    $nd.SelectSingleNode('cdr:y',$ns).InnerText=$vy.ToString('R',[Globalization.CultureInfo]::InvariantCulture)
   }
   $xf=$a.SelectSingleNode('.//a:xfrm',$ns);$off=$xf.SelectSingleNode('a:off',$ns);$ext=$xf.SelectSingleNode('a:ext',$ns)
   $off.SetAttribute('x',[string][long]($g.x*12700));$off.SetAttribute('y',[string][long]($g.y*12700))
   $ext.SetAttribute('cx',[string][long]($g.w*12700));$ext.SetAttribute('cy',[string][long]($g.h*12700))
   if($g.flipV){$xf.SetAttribute('flipV','1')}else{$xf.RemoveAttribute('flipV')}
   if($g.flipH){$xf.SetAttribute('flipH','1')}else{$xf.RemoveAttribute('flipH')}
  }
  SaveXml $name $doc
 }
}finally{$zip.Dispose()}
Write-Output ('CHARTS_BUILT='+$Path+' quarters='+$n+' groups='+$groups.Count)
