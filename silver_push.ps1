# 纽约白银 / 布伦特原油 · 每 30 分钟按交易框架分析并推送到微信（PushPlus / Server酱）
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File silver_push.ps1 [-DryRun] [-Force]
#   -DryRun  只生成报告（last_report.md），不推送
#   -Force   休市时也生成报告
param([switch]$DryRun,[switch]$Force,[string]$Sym='')
# 不带 -Sym 时依次分析白银和原油（各自一个子进程，互不影响）
if(-not $Sym){$ec=0;foreach($s in 'SI','OIL'){$a=@('-NoProfile','-ExecutionPolicy','Bypass','-File',$MyInvocation.MyCommand.Path,'-Sym',$s);if($DryRun){$a+='-DryRun'};if($Force){$a+='-Force'};& powershell.exe @a;if($LASTEXITCODE -ne 0){$ec=$LASTEXITCODE}};exit $ec}
$INS=@{SI=@{name='白银';full='纽约白银';yh='SI=F';U=1.0;UP=1.0;suf=''};OIL=@{name='原油';full='布伦特原油';yh='BZ=F';U=1.3;UP=0.65;suf='_OIL'}}[$Sym]
if(-not $INS){Write-Output "未知品种 $Sym";exit 1}
$U=$INS.U;$UP=$INS.UP
$ErrorActionPreference='Stop'
$ProgressPreference='SilentlyContinue'
$Root=Split-Path -Parent $MyInvocation.MyCommand.Path
$CfgPath=Join-Path $Root 'push_config.json'
$LogPath=Join-Path $Root ('push_log'+$INS.suf+'.txt')
$ReportPath=Join-Path $Root ('last_report'+$INS.suf+'.md')
$StatePath=Join-Path $Root ('push_state'+$INS.suf+'.json')
function Write-Log($m){Add-Content -Path $LogPath -Value ((Get-Date -Format 'yyyy-MM-dd HH:mm:ss')+'  '+$m) -Encoding UTF8}
function F3($v){if([double]::IsNaN($v)){'--'}else{([double]$v).ToString('0.000')}}
function F2($v){if([double]::IsNaN($v)){'--'}else{([double]$v).ToString('0.00')}}
function F1($v){if([double]::IsNaN($v)){'--'}else{([double]$v).ToString('0.0')}}

try{
# ---------------- 抓取数据 ----------------
Add-Type -AssemblyName System.Net.Http
$g=[Text.Encoding]::GetEncoding(936)
$http=New-Object System.Net.Http.HttpClient
$http.Timeout=[TimeSpan]::FromSeconds(60)
$http.DefaultRequestHeaders.Referrer=[Uri]'https://finance.sina.com.cn/'
$mk='https://gu.sina.cn/ft/api/jsonp.php/var%20_X=/GlobalService.getMink?symbol='+$Sym+'&type='
$urls=[ordered]@{Q=('https://hq.sinajs.cn/list=hf_'+$Sym);K15=$mk+'15';K30=$mk+'30';K60=$mk+'60';K120=$mk+'120';K240=$mk+'240';KD=('https://stock2.finance.sina.com.cn/futures/api/jsonp.php/var%20_X=/GlobalFuturesService.getGlobalFuturesDailyKLine?symbol='+$Sym+'&source=web')}
$tasks=@{}
foreach($k in $urls.Keys){$tasks[$k]=$http.GetByteArrayAsync($urls[$k])}
try{[Threading.Tasks.Task]::WaitAll([Threading.Tasks.Task[]]@($tasks.Values),150000)|Out-Null}catch{}
function Get-Text($k){$t=$tasks[$k];if($t.Status -ne 'RanToCompletion'){throw "数据获取失败：$k"};$g.GetString($t.Result)}
function Get-Bars($k,$keep){
  $s=Get-Text $k;$a=$s.IndexOf('=(')+2;$e=$s.LastIndexOf(');')
  $arr=$s.Substring($a,$e-$a)|ConvertFrom-Json
  if($arr.Count -gt $keep){$arr=$arr[($arr.Count-$keep)..($arr.Count-1)]}
  $out=New-Object System.Collections.Generic.List[object]
  foreach($x in $arr){
    if($k -eq 'KD'){$out.Add([pscustomobject]@{t=[string]$x.date;o=[double]$x.open;h=[double]$x.high;l=[double]$x.low;c=[double]$x.close})}
    else{$out.Add([pscustomobject]@{t=[string]$x.d;o=[double]$x.o;h=[double]$x.h;l=[double]$x.l;c=[double]$x.c})}
  }
  return ,$out
}
$qs=Get-Text 'Q';$qs=$qs.Substring($qs.IndexOf('"')+1);$qs=$qs.Substring(0,$qs.IndexOf('"'));$qa=$qs.Split(',')
$Q=[pscustomobject]@{p=[double]$qa[0];bid=[double]$qa[2];ask=[double]$qa[3];hi=[double]$qa[4];lo=[double]$qa[5];time=$qa[6];ps=[double]$qa[7];open=[double]$qa[8];date=$qa[12]}
$qt=$Q.date+' '+$Q.time
$bjNow=[DateTime]::UtcNow.AddHours(8)
$age=($bjNow-[DateTime]::ParseExact($qt,'yyyy-MM-dd HH:mm:ss',$null)).TotalMinutes
if($age -gt 60 -and -not $Force){Write-Log ("休市或行情未更新（最新报价 {0}，已 {1:0} 分钟），本次不推送" -f $qt,$age);exit 0}

$all=@{}
foreach($k in 'K15','K30','K60','K120','K240'){$all[$k]=Get-Bars $k 700}
$all['KD']=Get-Bars 'KD' 300
# 只用已收盘的K线（分钟K线时间是结束时间）
$B=@{}
foreach($k in 'K15','K30','K60','K120','K240'){$l=New-Object System.Collections.Generic.List[object];foreach($x in $all[$k]){if($x.t -le $qt){$l.Add($x)}};$B[$k]=$l}
$B['KD']=$all['KD']

# ---------------- 指标 ----------------
function New-Arr($n){$a=New-Object double[] $n;for($i=0;$i -lt $n;$i++){$a[$i]=[double]::NaN};return ,$a}
function Get-SMA([double[]]$v,[int]$len){$n=$v.Length;$o=New-Arr $n;$s=0.0;for($i=0;$i -lt $n;$i++){$s+=$v[$i];if($i -ge $len){$s-=$v[$i-$len]};if($i -ge $len-1){$o[$i]=$s/$len}};return ,$o}
function Get-EMA([double[]]$v,[int]$len){$n=$v.Length;$o=New-Object double[] $n;$k=2.0/($len+1);for($i=0;$i -lt $n;$i++){if($i -eq 0){$o[0]=$v[0]}else{$o[$i]=$v[$i]*$k+$o[$i-1]*(1-$k)}};return ,$o}
function Get-Ind($b){
  $n=$b.Count;$c=New-Object double[] $n;for($i=0;$i -lt $n;$i++){$c[$i]=$b[$i].c}
  $r=@{n=$n;c=$c}
  foreach($m in 5,10,20,30,60){$r['ma'+$m]=Get-SMA $c $m}
  $e12=Get-EMA $c 12;$e26=Get-EMA $c 26;$dif=New-Object double[] $n;for($i=0;$i -lt $n;$i++){$dif[$i]=$e12[$i]-$e26[$i]}
  $dea=Get-EMA $dif 9;$hist=New-Object double[] $n;for($i=0;$i -lt $n;$i++){$hist[$i]=2*($dif[$i]-$dea[$i])}
  $r.dif=$dif;$r.dea=$dea;$r.hist=$hist
  $mid=$r.ma20;$up=New-Arr $n;$dn=New-Arr $n;$bw=New-Arr $n
  for($i=19;$i -lt $n;$i++){$s=0.0;for($j=$i-19;$j -le $i;$j++){$s+=($c[$j]-$mid[$i])*($c[$j]-$mid[$i])};$sd=[Math]::Sqrt($s/20);$up[$i]=$mid[$i]+2*$sd;$dn[$i]=$mid[$i]-2*$sd;$bw[$i]=($up[$i]-$dn[$i])/$mid[$i]*100}
  $r.up=$up;$r.dn=$dn;$r.bw=$bw
  $K=New-Object double[] $n;$D=New-Object double[] $n;$kk=50.0;$dd=50.0
  for($i=0;$i -lt $n;$i++){$hh=-1e9;$ll=1e9;for($j=[Math]::Max(0,$i-8);$j -le $i;$j++){if($b[$j].h -gt $hh){$hh=$b[$j].h};if($b[$j].l -lt $ll){$ll=$b[$j].l}};if($hh -gt $ll){$rsv=($c[$i]-$ll)/($hh-$ll)*100}else{$rsv=50};$kk=(2*$kk+$rsv)/3;$dd=(2*$dd+$kk)/3;$K[$i]=$kk;$D[$i]=$dd}
  $r.K=$K;$r.D=$D
  $r6=New-Arr $n;$u=0.0;$a=0.0
  for($i=1;$i -lt $n;$i++){$dlt=$c[$i]-$c[$i-1];$u=([Math]::Max($dlt,0)+5*$u)/6;$a=([Math]::Abs($dlt)+5*$a)/6;if($a -gt 0){$r6[$i]=$u/$a*100}}
  $r.r6=$r6
  return $r
}
function Get-Slow($X,$n){if($X.dif[$n] -gt $X.dea[$n] -and $X.c[$n] -gt $X.ma20[$n]){1}elseif($X.dif[$n] -lt $X.dea[$n] -and $X.c[$n] -lt $X.ma20[$n]){-1}else{0}}
function Get-Fast($X,$n){if($n -lt 1){return 0};$hs=$X.hist[$n]-$X.hist[$n-1];if($hs -gt 0 -and $X.K[$n] -gt $X.D[$n]){1}elseif($hs -lt 0 -and $X.K[$n] -lt $X.D[$n]){-1}else{0}}
function Find-Idx($b,$t){$lo=0;$hi=$b.Count-1;$r=-1;while($lo -le $hi){$m=[int][Math]::Floor(($lo+$hi)/2);if($b[$m].t -le $t){$r=$m;$lo=$m+1}else{$hi=$m-1}};return $r}
function DirTxt($d){if($d -gt 0){'多'}elseif($d -lt 0){'空'}else{'中性'}}

$IND=@{};foreach($k in $B.Keys){$IND[$k]=Get-Ind $B[$k]}
$n15=$B.K15.Count-1;$n30=$B.K30.Count-1;$n60=$B.K60.Count-1;$n120=$B.K120.Count-1;$n240=$B.K240.Count-1;$nD=$B.KD.Count-1
$P=$Q.p

# ---------------- 1. D 方案共振（15/60 慢 + 2 小时快） ----------------
function Get-Res($i15){$t=$B.K15[$i15].t;$j=Find-Idx $B.K60 $t;$k=Find-Idx $B.K120 $t;if($j -lt 0 -or $k -lt 1){return 0};$a=Get-Slow $IND.K15 $i15;$b2=Get-Slow $IND.K60 $j;$c2=Get-Fast $IND.K120 $k;if($a -eq $b2 -and $b2 -eq $c2){$a}else{0}}
$res=Get-Res $n15
$since=$n15;while($since -gt $n15-96 -and (Get-Res ($since-1)) -eq $res){$since--}
$s15=Get-Slow $IND.K15 $n15;$s60=Get-Slow $IND.K60 $n60;$f120=Get-Fast $IND.K120 $n120
if($res -ne 0){$resTxt=("{0}头共振中（{1} 起，当时 {2}）" -f (DirTxt $res),$B.K15[$since].t.Substring(5,11),(F3 $B.K15[$since].c))}
else{$sum=$s15+$s60+$f120;if($sum -ge 2){$resTxt='无共振，偏多差一个周期'}elseif($sum -le -2){$resTxt='无共振，偏空差一个周期'}else{$resTxt='无共振，周期分歧'}}
# ---------------- 1b. 大周期共振（60/2小时/4小时 趋势判断）+ 小周期反弹入场 ----------------
function Get-Big($t){$j=Find-Idx $B.K60 $t;$k=Find-Idx $B.K120 $t;$m=Find-Idx $B.K240 $t;if($j -lt 0 -or $k -lt 0 -or $m -lt 0){return 0};$a=Get-Slow $IND.K60 $j;$b2=Get-Slow $IND.K120 $k;$c2=Get-Slow $IND.K240 $m;if($a -ne 0 -and $a -eq $b2 -and $b2 -eq $c2){$a}else{0}}
function Get-Reb($i15,$bd){$j=Find-Idx $B.K30 $B.K15[$i15].t;((Get-Slow $IND.K15 $i15) -eq -$bd) -or ($j -ge 0 -and (Get-Slow $IND.K30 $j) -eq -$bd)}
function Get-SqR($i){$X=$IND.K15;$c=0;$m=0;for($j=[Math]::Max(0,$i-119);$j -le $i;$j++){if(-not [double]::IsNaN($X.bw[$j])){$m++;if($X.bw[$j] -lt $X.bw[$i]){$c++}}};$c/[Math]::Max(1,$m)}
# 收口突破：前一根 15 分带宽处于近 120 根最窄 15%，本根实体占 60% 以上的大K线收在前一根布林上轨之上（或下轨之下）
$SQB=$null
for($i=$n15-7;$i -le $n15;$i++){if((Get-SqR ($i-1)) -gt 0.15){continue};$b0=$B.K15[$i];$rg=$b0.h-$b0.l;if($rg -le 0){continue};$sd=0
  if($b0.c -gt $IND.K15.up[$i-1] -and ($b0.c-$b0.o) -ge 0.6*$rg){$sd=1}elseif($b0.c -lt $IND.K15.dn[$i-1] -and ($b0.o-$b0.c) -ge 0.6*$rg){$sd=-1};if($sd -eq 0){continue}
  $bh=-1e9;$bl=1e9;for($j=$i-12;$j -lt $i;$j++){$bh=[Math]::Max($bh,$B.K15[$j].h);$bl=[Math]::Min($bl,$B.K15[$j].l)}
  $stp=if($sd -gt 0){$bl-0.05*$U}else{$bh+0.05*$U};$rsk2=[Math]::Abs($b0.c-$stp)
  $SQB=[pscustomobject]@{dir=$sd;t=$b0.t;en=$b0.c;hi=$bh;lo=$bl;stop=$stp;tg=$b0.c+$sd*2*$rsk2;bw=$IND.K15.bw[$i-1]}}
$sqNow=((Get-SqR $n15) -le 0.15);$bxh=-1e9;$bxl=1e9;for($j=$n15-11;$j -le $n15;$j++){$bxh=[Math]::Max($bxh,$B.K15[$j].h);$bxl=[Math]::Min($bxl,$B.K15[$j].l)}
$big=Get-Big $B.K15[$n15].t
$s30=Get-Slow $IND.K30 $n30
$g60=Get-Slow $IND.K60 $n60;$g120=Get-Slow $IND.K120 $n120;$g240=Get-Slow $IND.K240 $n240
$bigSince=$n15;while($bigSince -gt $n15-192 -and (Get-Big $B.K15[$bigSince-1].t) -eq $big){$bigSince--}
# 入场信号：大周期同向，之前 8 根 15 分里出现过逆向反弹（15 或 30 分趋势判断反向），本根 15 分拐点判断重新转回大周期方向
$PS=$null
for($i=$n15-7;$i -le $n15;$i++){$bd=Get-Big $B.K15[$i].t;if($bd -eq 0){continue}
  if((Get-Fast $IND.K15 $i) -ne $bd -or (Get-Fast $IND.K15 ($i-1)) -eq $bd){continue}
  $rb=$false;for($qq=$i-8;$qq -lt $i;$qq++){if((Get-Big $B.K15[$qq].t) -eq $bd -and (Get-Reb $qq $bd)){$rb=$true;break}};if(-not $rb){continue}
  $ext=$B.K15[$i].c;for($qq=$i-12;$qq -le $i;$qq++){if($bd -lt 0){$ext=[Math]::Max($ext,$B.K15[$qq].h)}else{$ext=[Math]::Min($ext,$B.K15[$qq].l)}}
  $en=$B.K15[$i].c;$rsk=[Math]::Max(0.15*$U,[Math]::Abs($en-($ext-$bd*0.05*$U)))
  $PS=[pscustomobject]@{dir=$bd;t=$B.K15[$i].t;en=$en;stop=$en-$bd*$rsk;tg=$en+$bd*2*$rsk;ext=$ext;sq=((Get-SqR $i) -le 0.15)}}
if($PS -and $SQB -and $SQB.dir -ne $PS.dir -and $SQB.t -ge $PS.t){$PS=$null}  # 收口已反向破局，顺势信号作废
$rebNow=($big -ne 0) -and (Get-Reb $n15 $big)
if($big -ne 0){$bigTxt=("{0}头大周期共振（60分、2小时、4小时同为{0}，{1} 起）" -f (DirTxt $big),$B.K15[$bigSince].t.Substring(5,11))}
else{$bigTxt=("大周期未共振（60分 {0} · 2小时 {1} · 4小时 {2}）" -f (DirTxt $g60),(DirTxt $g120),(DirTxt $g240))}

# ---------------- 2. 找大势（日线 / 240） ----------------
$DY=$IND.KD;$dp=$DY.c[$nD]
$dTrend=if($DY.ma30[$nD] -lt $DY.ma60[$nD] -and $dp -lt $DY.ma60[$nD]){'中长期空头排列（MA30<MA60）'}elseif($DY.ma30[$nD] -gt $DY.ma60[$nD] -and $dp -gt $DY.ma30[$nD]){'中长期多头排列'}else{'中长期均线交织'}
$dShort=if($dp -gt $DY.ma5[$nD] -and $dp -gt $DY.ma10[$nD] -and $dp -gt $DY.ma20[$nD]){'短期站上 MA5/10/20'}elseif($dp -lt $DY.ma5[$nD] -and $dp -lt $DY.ma10[$nD] -and $dp -lt $DY.ma20[$nD]){'短期跌破 MA5/10/20'}else{'短期均线缠绕'}
$h=$IND.K240;$hp=$h.c[$n240]
$h240=if($hp -gt $h.ma20[$n240] -and $hp -gt $h.ma60[$n240]){'偏多（价格在 MA20/MA60 之上）'}elseif($hp -lt $h.ma20[$n240] -and $hp -lt $h.ma60[$n240]){'偏空（价格在 MA20/MA60 之下）'}else{'整理'}
$h240m=if($h.dif[$n240] -gt $h.dea[$n240]){'MACD 金叉'}else{'MACD 死叉'}
if($h.hist[$n240] -gt $h.hist[$n240-1]){$h240m+='，柱子向多'}else{$h240m+='，柱子向空'}

# ---------------- 3. 道氏结构（15 分钟，2 美元波段） ----------------
function Get-Zigzag($b,[double]$th){
  $piv=New-Object System.Collections.Generic.List[object];$dz=0;$hiI=0;$loI=0;$ext=0
  for($i=1;$i -lt $b.Count;$i++){
    if($dz -eq 0){if($b[$i].h -gt $b[$hiI].h){$hiI=$i};if($b[$i].l -lt $b[$loI].l){$loI=$i}
      if($b[$hiI].h-$b[$loI].l -ge $th){if($hiI -gt $loI){$piv.Add([pscustomobject]@{i=$loI;p=$b[$loI].l;type='L'});$dz=1;$ext=$hiI}else{$piv.Add([pscustomobject]@{i=$hiI;p=$b[$hiI].h;type='H'});$dz=-1;$ext=$loI}};continue}
    if($dz -eq 1){if($b[$i].h -ge $b[$ext].h){$ext=$i};if($b[$ext].h-$b[$i].l -ge $th){$piv.Add([pscustomobject]@{i=$ext;p=$b[$ext].h;type='H'});$dz=-1;$e2=$i;for($j=$ext+1;$j -le $i;$j++){if($b[$j].l -le $b[$e2].l){$e2=$j}};$ext=$e2}}
    else{if($b[$i].l -le $b[$ext].l){$ext=$i};if($b[$i].h-$b[$ext].l -ge $th){$piv.Add([pscustomobject]@{i=$ext;p=$b[$ext].l;type='L'});$dz=1;$e2=$i;for($j=$ext+1;$j -le $i;$j++){if($b[$j].h -ge $b[$e2].h){$e2=$j}};$ext=$e2}}
  }
  return [pscustomobject]@{piv=$piv;ext=$ext;dz=$dz}
}
$z2=Get-Zigzag $B.K15 (2.0*$U)
$lows=@($z2.piv|Where-Object{$_.type -eq 'L'}|Select-Object -Last 3);$highs=@($z2.piv|Where-Object{$_.type -eq 'H'}|Select-Object -Last 3)
# 当前还没被 2 美元反向波动确认的最新高点/低点，也计入结构（标“未确认”）
$prov=$null
if($z2.dz -eq -1){$prov=[pscustomobject]@{i=$z2.ext;p=$B.K15[$z2.ext].l;type='L'};$lows=@($lows|Select-Object -Last 2)+$prov}
elseif($z2.dz -eq 1){$prov=[pscustomobject]@{i=$z2.ext;p=$B.K15[$z2.ext].h;type='H'};$highs=@($highs|Select-Object -Last 2)+$prov}
function PivTxt($arr){($arr|ForEach-Object{if($prov -and $_.i -eq $prov.i){(F3 $_.p)+'（未确认）'}else{F3 $_.p}}) -join ' → '}
$lowTxt=PivTxt $lows;$highTxt=PivTxt $highs
$lowUp=($lows.Count -ge 2 -and $lows[-1].p -gt $lows[-2].p);$highUp=($highs.Count -ge 2 -and $highs[-1].p -gt $highs[-2].p)
$dow=if($lowUp -and $highUp){'高低点同步抬高，上升结构'}elseif(-not $lowUp -and -not $highUp){'高低点同步降低，下降结构'}elseif($lowUp){'低点抬高、高点受压，收敛整理'}else{'高点抬高、低点下移，扩散震荡'}
$lastLow=if($lows.Count){$lows[-1].p}else{[double]::NaN};$lastHigh=if($highs.Count){$highs[-1].p}else{[double]::NaN}
# 最近一段 2 美元波段的斐波那契
$fib=@()
if($z2.piv.Count -ge 2){$pa=$z2.piv[$z2.piv.Count-2];$pb=$z2.piv[$z2.piv.Count-1];$rng=$pb.p-$pa.p
  foreach($r in 0.382,0.5,0.618){$fib+=[pscustomobject]@{p=$pb.p-$rng*$r;lab=('斐波那契 {0}%（{1}→{2}）' -f ($r*100),(F2 $pa.p),(F2 $pb.p))}}}

# ---------------- 4. 支撑 / 压力（前高前低、顶底转换、均线、布林、斐波那契、整数关口） ----------------
$lv=New-Object System.Collections.Generic.List[object]
$z1=Get-Zigzag $B.K15 (1.0*$U)
foreach($pv in @($z1.piv|Select-Object -Last 14)){
  $dt=$B.K15[$pv.i].t.Substring(5,5)
  if($pv.type -eq 'H'){if($pv.p -lt $P){$lab="顶底转换（$dt 前高→支撑）"}else{$lab="$dt 前高"}}
  else{if($pv.p -gt $P){$lab="底顶转换（$dt 前低→压力）"}else{$lab="$dt 前低"}}
  $lv.Add([pscustomobject]@{p=$pv.p;lab=$lab})}
foreach($f in $fib){$lv.Add($f)}
$lv.Add([pscustomobject]@{p=$Q.hi;lab='今日最高'});$lv.Add([pscustomobject]@{p=$Q.lo;lab='今日最低'})
$lv.Add([pscustomobject]@{p=$IND.K120.up[$n120];lab='2小时布林上轨'});$lv.Add([pscustomobject]@{p=$IND.K120.ma20[$n120];lab='2小时布林中轨'});$lv.Add([pscustomobject]@{p=$IND.K120.dn[$n120];lab='2小时布林下轨'})
$lv.Add([pscustomobject]@{p=$IND.K240.up[$n240];lab='240分布林上轨'});$lv.Add([pscustomobject]@{p=$IND.K240.dn[$n240];lab='240分布林下轨'})
$lv.Add([pscustomobject]@{p=$IND.K60.ma20[$n60];lab='60分MA20'});$lv.Add([pscustomobject]@{p=$IND.K240.ma20[$n240];lab='240分MA20'})
$lv.Add([pscustomobject]@{p=$DY.ma20[$nD];lab='日线MA20'});$lv.Add([pscustomobject]@{p=$DY.ma30[$nD];lab='日线MA30'})
for($x=[Math]::Floor($P)-2;$x -le [Math]::Ceiling($P)+2;$x++){$lv.Add([pscustomobject]@{p=[double]$x;lab='整数关口'})}

# ---------------- 订单块 OB / 缺口 FVG / 诱多诱空 ----------------
function Get-ATR($b,$k){$n=$b.Count;$s=0.0;for($i=$n-$k;$i -lt $n;$i++){$s+=$b[$i].h-$b[$i].l};$s/$k}
function Get-Zones($b,[string]$tag){
  $n=$b.Count;$atr=Get-ATR $b 14;$res=New-Object System.Collections.Generic.List[object];$st=[Math]::Max(2,$n-150)
  for($i=$st;$i -lt $n;$i++){
    if($b[$i].l -gt $b[$i-2].h -and ($b[$i].l-$b[$i-2].h) -ge 0.15*$atr){$zl=$b[$i-2].h;$zh=$b[$i].l;$m=1e9;for($j=$i+1;$j -lt $n;$j++){if($b[$j].l -lt $m){$m=$b[$j].l}}
      if($m -gt $zl){$res.Add([pscustomobject]@{kind='FVG';dir=1;lo=$zl;hi=[Math]::Min($zh,$m);t=$b[$i-1].t;tf=$tag})}}
    if($b[$i].h -lt $b[$i-2].l -and ($b[$i-2].l-$b[$i].h) -ge 0.15*$atr){$zh=$b[$i-2].l;$zl=$b[$i].h;$m=-1e9;for($j=$i+1;$j -lt $n;$j++){if($b[$j].h -gt $m){$m=$b[$j].h}}
      if($m -lt $zh){$res.Add([pscustomobject]@{kind='FVG';dir=-1;lo=[Math]::Max($zl,$m);hi=$zh;t=$b[$i-1].t;tf=$tag})}}
  }
  $seen=@{}
  for($i=$st;$i -lt $n-3;$i++){$mv=$b[$i+3].c-$b[$i].c
    if($mv -ge 2.5*$atr){$k=$i;while($k -gt 0 -and $b[$k].c -ge $b[$k].o){$k--}
      if($b[$k].c -lt $b[$k].o -and -not $seen["B$k"]){$seen["B$k"]=1;$ok=$true;for($j=$k+1;$j -lt $n;$j++){if($b[$j].c -lt $b[$k].l){$ok=$false;break}};if($ok){$res.Add([pscustomobject]@{kind='OB';dir=1;lo=$b[$k].l;hi=$b[$k].h;t=$b[$k].t;tf=$tag})}}}
    if(-$mv -ge 2.5*$atr){$k=$i;while($k -gt 0 -and $b[$k].c -le $b[$k].o){$k--}
      if($b[$k].c -gt $b[$k].o -and -not $seen["S$k"]){$seen["S$k"]=1;$ok=$true;for($j=$k+1;$j -lt $n;$j++){if($b[$j].c -gt $b[$k].h){$ok=$false;break}};if($ok){$res.Add([pscustomobject]@{kind='OB';dir=-1;lo=$b[$k].l;hi=$b[$k].h;t=$b[$k].t;tf=$tag})}}}
  }
  return ,$res
}
# 诱多：冲破前高（前 $ref 根里的最高点）但 3 根内收回前高下方，且现在仍在前高下方；诱空反之
function Get-Traps($b,[string]$tag,[int]$look,[int]$ref){
  $n=$b.Count;$atr=Get-ATR $b 14;$res=New-Object System.Collections.Generic.List[object];$done=@{}
  for($j=$n-$look;$j -lt $n;$j++){
    $h0=-1e9;$l0=1e9;for($k=$j-$ref;$k -le $j-3;$k++){if($b[$k].h -gt $h0){$h0=$b[$k].h};if($b[$k].l -lt $l0){$l0=$b[$k].l}}
    if($b[$j].h -gt $h0 -and $b[$j-1].h -le $h0 -and -not $done["H$h0"]){
      $bk=$false;for($k=$j;$k -le [Math]::Min($n-1,$j+3);$k++){if($b[$k].c -lt $h0){$bk=$true;break}}
      $ext=-1e9;for($k=$j;$k -lt $n;$k++){if($b[$k].h -gt $ext){$ext=$b[$k].h}}
      if($bk -and $b[$n-1].c -lt $h0 -and ($ext-$h0) -lt 1.5*$atr){$done["H$h0"]=1;$res.Add([pscustomobject]@{dir=1;lvl=$h0;ext=$ext;t=$b[$j].t;tf=$tag;age=$n-1-$j})}}
    if($b[$j].l -lt $l0 -and $b[$j-1].l -ge $l0 -and -not $done["L$l0"]){
      $bk=$false;for($k=$j;$k -le [Math]::Min($n-1,$j+3);$k++){if($b[$k].c -gt $l0){$bk=$true;break}}
      $ext=1e9;for($k=$j;$k -lt $n;$k++){if($b[$k].l -lt $ext){$ext=$b[$k].l}}
      if($bk -and $b[$n-1].c -gt $l0 -and ($l0-$ext) -lt 1.5*$atr){$done["L$l0"]=1;$res.Add([pscustomobject]@{dir=-1;lvl=$l0;ext=$ext;t=$b[$j].t;tf=$tag;age=$n-1-$j})}}
  }
  return ,$res
}
# 成交量：新浪没有量，用 Yahoo SI=F 小时线（取不到就跳过）
$VOL=@{}
try{
  $yc=New-Object System.Net.Http.HttpClient;$yc.Timeout=[TimeSpan]::FromSeconds(30);$yc.DefaultRequestHeaders.Add('User-Agent','Mozilla/5.0')
  $yj=$yc.GetStringAsync('https://query1.finance.yahoo.com/v8/finance/chart/'+$INS.yh+'?interval=60m&range=10d').Result|ConvertFrom-Json
  $yr=$yj.chart.result[0];$yv=$yr.indicators.quote[0].volume;$hist=New-Object System.Collections.Generic.List[double]
  for($i=0;$i -lt $yr.timestamp.Count;$i++){if($null -eq $yv[$i]){continue}
    $key=[DateTimeOffset]::FromUnixTimeSeconds($yr.timestamp[$i]).UtcDateTime.AddHours(8).ToString('yyyy-MM-dd HH:00')
    $avg=if($hist.Count -ge 20){($hist.GetRange($hist.Count-20,20)|Measure-Object -Average).Average}else{0}
    $VOL[$key]=[pscustomobject]@{v=[double]$yv[$i];r=$(if($avg -gt 0){$yv[$i]/$avg}else{[double]::NaN})};$hist.Add([double]$yv[$i])}
}catch{}
# 某根K线（结束时间 $t）所在小时的量比
function Get-VR([string]$t,[int]$tf){$s=[DateTime]::ParseExact($t,'yyyy-MM-dd HH:mm:ss',$null).AddMinutes(-$tf).ToString('yyyy-MM-dd HH:00');if($VOL.ContainsKey($s)){$VOL[$s].r}else{[double]::NaN}}
$ZN=New-Object System.Collections.Generic.List[object]
foreach($zz in (Get-Zones $B.K60 '60分')){$ZN.Add($zz)};foreach($zz in (Get-Zones $B.K240 '240分')){$ZN.Add($zz)}
$ZN=@($ZN|Where-Object{[Math]::Abs((($_.lo+$_.hi)/2)-$P) -le 3*$U})
foreach($zz in $ZN){$nm=('{0}{1}{2}' -f $zz.tf,$(if($zz.dir -gt 0){'看涨'}else{'看跌'}),$zz.kind);$lv.Add([pscustomobject]@{p=$(if($zz.dir -gt 0){$zz.hi}else{$zz.lo});lab=$nm})}
$TR=New-Object System.Collections.Generic.List[object]
foreach($t in (Get-Traps $B.K60 '60分' 48 48)){$TR.Add($t)};foreach($t in (Get-Traps $B.K15 '15分' 32 96)){$TR.Add($t)}
function Merge-Levels($arr,[bool]$desc){
  $s=if($desc){@($arr|Sort-Object p -Descending)}else{@($arr|Sort-Object p)}
  $out=New-Object System.Collections.Generic.List[object]
  foreach($x in $s){if($out.Count -and [Math]::Abs($out[$out.Count-1].p-$x.p) -le 0.12*$U){$o=$out[$out.Count-1];if($o.labs -notcontains $x.lab){$o.labs+=$x.lab};$o.lo=[Math]::Min($o.lo,$x.p);$o.hi=[Math]::Max($o.hi,$x.p)}else{$out.Add([pscustomobject]@{p=$x.p;lo=$x.p;hi=$x.p;labs=@($x.lab)})}}
  return ,$out
}
$sup=Merge-Levels @($lv|Where-Object{$_.p -lt $P-0.03*$U -and -not [double]::IsNaN($_.p)}) $true
$resi=Merge-Levels @($lv|Where-Object{$_.p -gt $P+0.03*$U -and -not [double]::IsNaN($_.p)}) $false
function Zone($z){if($z.hi-$z.lo -ge 0.01){(F2 $z.lo)+'–'+(F2 $z.hi)}else{F2 $z.p}}

# ---------------- 5. 均值回归 / 15 分钟收口 ----------------
function Get-PB($Ix,$i){($Ix.c[$i]-$Ix.dn[$i])/($Ix.up[$i]-$Ix.dn[$i])*100}
function Get-Dev($Ix,$i){($Ix.c[$i]-$Ix.ma20[$i])/$Ix.ma20[$i]*100}
$pb15=Get-PB $IND.K15 $n15;$pb60=Get-PB $IND.K60 $n60;$dev15=Get-Dev $IND.K15 $n15;$dev60=Get-Dev $IND.K60 $n60
$mr=@()
if($pb15 -gt 100 -or $dev15 -gt 0.8*$UP){$mr+='15分向上乖离过大'};if($pb15 -lt 0 -or $dev15 -lt -0.8*$UP){$mr+='15分向下乖离过大'}
if($pb60 -gt 100 -or $dev60 -gt 1.5*$UP){$mr+='60分向上乖离过大'};if($pb60 -lt 0 -or $dev60 -lt -1.5*$UP){$mr+='60分向下乖离过大'}
$mrTxt=if($mr.Count){($mr -join '、')+'，有回归中轨的需求，不宜追'}else{'各周期离中轨不远，均值回归不是主导力量'}
$bwNow=$IND.K15.bw[$n15];$bwHist=@();for($i=[Math]::Max(0,$n15-119);$i -le $n15;$i++){if(-not [double]::IsNaN($IND.K15.bw[$i])){$bwHist+=$IND.K15.bw[$i]}}
$bwRank=@($bwHist|Where-Object{$_ -lt $bwNow}).Count/[Math]::Max(1,$bwHist.Count)
$sq=if($bwRank -le 0.15){("15分布林极度收口（带宽 {0}%，近120根最窄 {1:0}%），上轨 {2} / 下轨 {3}，等破局K线" -f (F2 $bwNow),($bwRank*100),(F3 $IND.K15.up[$n15]),(F3 $IND.K15.dn[$n15]))}else{("15分布林带宽 {0}%（近120根分位 {1:0}%），未收口" -f (F2 $bwNow),($bwRank*100))}

# ---------------- 6. 盈亏比 ≥ 2 ----------------
# 止损放在结构高低点之外（道氏），目标看下一个“强”价位区（≥2 个来源叠加，或前高前低/顶底转换），且距离至少 0.5
$allz=Merge-Levels @($lv|Where-Object{-not [double]::IsNaN($_.p)}) $false
function Test-Strong($z){($z.labs.Count -ge 2) -or (($z.labs -join ' ') -match '前高|前低|顶底|底顶|OB')}
function Get-TgtUp($x){foreach($z in $allz){if($z.lo -ge $x+0.5*$U -and (Test-Strong $z)){return $z}};return $null}
function Get-TgtDn($x){for($i=$allz.Count-1;$i -ge 0;$i--){$z=$allz[$i];if($z.hi -le $x-0.5*$U -and (Test-Strong $z)){return $z}};return $null}
function Get-StopLong($x){$c=@($z2.piv|Where-Object{$_.type -eq 'L'})+@($prov|Where-Object{$_ -and $_.type -eq 'L'});foreach($pv in @($c|Sort-Object p -Descending)){if($pv.p -le $x-0.3*$U){return $pv.p-0.05*$U}};return [double]::NaN}
function Get-StopShort($x){$c=@($z2.piv|Where-Object{$_.type -eq 'H'})+@($prov|Where-Object{$_ -and $_.type -eq 'H'});foreach($pv in @($c|Sort-Object p)){if($pv.p -ge $x+0.3*$U){return $pv.p+0.05*$U}};return [double]::NaN}
function Get-RR($dir,$entry,$name){
  if($dir -gt 0){$st=Get-StopLong $entry;$tz=Get-TgtUp $entry;if(-not $tz -or [double]::IsNaN($st)){return $null};$tg=$tz.lo;$ratio=($tg-$entry)/($entry-$st)}
  else{$st=Get-StopShort $entry;$tz=Get-TgtDn $entry;if(-not $tz -or [double]::IsNaN($st)){return $null};$tg=$tz.hi;$ratio=($entry-$tg)/($st-$entry)}
  $mark=if($ratio -ge 2){'✅'}else{'❌'}
  return ("{0}：进场 {1} · 止损 {2} · 目标 {3}（{4}）· 盈亏比 {5} {6}" -f $name,(F2 $entry),(F2 $st),(F2 $tg),(($tz.labs|Select-Object -First 2) -join '、'),(F1 $ratio),$mark)
}
$rr=@()
$rr+=Get-RR 1 $P '现价做多'
$rr+=Get-RR (-1) $P '现价做空'
$sk=@($sup|Select-Object -First 3|Where-Object{Test-Strong $_}|Select-Object -First 1)
if($sk.Count){$rr+=Get-RR 1 $sk[0].hi ('回踩 '+(Zone $sk[0])+' 做多')}
$rk=@($resi|Select-Object -First 3|Where-Object{Test-Strong $_}|Select-Object -First 1)
if($rk.Count){$rr+=Get-RR (-1) $rk[0].lo ('反弹到 '+(Zone $rk[0])+' 做空')}
$rr=@($rr|Where-Object{$_})

# ---------------- 报告 ----------------
$chg=$P-$Q.ps;$pct=$chg/$Q.ps*100
$state=$null;if(Test-Path $StatePath){try{$state=Get-Content $StatePath -Raw -Encoding UTF8|ConvertFrom-Json}catch{}}
$isNew=($res -ne 0 -and ($null -eq $state -or [int]$state.res -ne $res))
$isNewBig=($big -ne 0 -and ($null -eq $state -or [int]$state.big -ne $big));$isNewPS=($PS -and ($null -eq $state -or [string]$state.psig -ne $PS.t))
$tag=''
if($isNewPS){$tag+=$(if($PS.dir -lt 0){'【顺势做空信号】'}else{'【顺势做多信号】'})}
if($isNewBig){$tag+=$(if($big -lt 0){'【大周期共振·空】'}else{'【大周期共振·多】'})}
if($isNew){$tag+='【新共振】'}
$isNewSQ=($SQB -and ($null -eq $state -or [string]$state.sqb -ne $SQB.t))
if($isNewSQ){$tag=$(if($SQB.dir -gt 0){'【收口突破·多】'}else{'【收口突破·空】'})+$tag}
$title=("{0}{5} {1} {2}{3}% | {4}" -f $tag,(F3 $P),$(if($chg -ge 0){'+'}else{''}),(F2 $pct),$resTxt,$INS.name)
$sb=New-Object System.Text.StringBuilder
function L($s){[void]$sb.AppendLine($s)}
L ("**{3} {0}**（{1} {2}%）  " -f (F3 $P),$(if($chg -ge 0){'+'+(F3 $chg)}else{F3 $chg}),(F2 $pct),$INS.full)
L ("北京时间 {0} · 今日 {1}–{2} · 昨结 {3}" -f $qt.Substring(5,11),(F3 $Q.lo),(F3 $Q.hi),(F3 $Q.ps))
L ''
L '**① 周期共振（15/60 看趋势 + 2小时看拐点）**'
L ("- {0}" -f $resTxt)
L ("- 15分 {0} · 60分 {1} · 2小时 {2}" -f (DirTxt $s15),(DirTxt $s60),(DirTxt $f120))
L ''
L '**①b 大周期共振 + 小周期反弹（60分/2小时/4小时定方向，15/30分找入场）**'
L ("- {0}" -f $bigTxt)
if($big -ne 0){$wd=if($big -lt 0){'反弹'}else{'回调'};$ed=if($big -lt 0){'空'}else{'多'}
  if($PS){}elseif($rebNow){L ("- 15分 {0} · 30分 {1}：小周期正在逆向{2}，是顺大周期做{3}的准备阶段。等 15 分拐点判断转{3}再进场，别提前" -f (DirTxt $s15),(DirTxt $s30),$wd,$ed)}
  else{L ("- 15分 {0} · 30分 {1}：小周期与大周期同向，不追，等下一次{2}" -f (DirTxt $s15),(DirTxt $s30),$wd)}}
if($PS){$sn=if($PS.dir -lt 0){'做空'}else{'做多'};$ex=if($PS.dir -lt 0){'反弹高点'}else{'回调低点'}
  L ("- **顺势{0}信号**（{1}，15 分拐点转回大周期方向）：进场 {2} · 止损 {3}（{4} {5} 外）· 2 倍目标 {6}" -f $sn,$PS.t.Substring(5,11),(F3 $PS.en),(F3 $PS.stop),$ex,(F3 $PS.ext),(F3 $PS.tg))
  $pz=if($PS.dir -lt 0){Get-TgtDn $PS.en}else{Get-TgtUp $PS.en};if($pz){L ("- 途中最近的强支撑/压力：{0}（{1}），到这里先减仓" -f (Zone $pz),(($pz.labs|Select-Object -First 2) -join '、'))}
  if($PS.sq){L '- ⚠ 这个信号出现在 15 分极度收口里（12/11 13:45 就有一次这样被止损），可靠性低：最好等收口破局方向和大周期一致再进'}
  if([Math]::Abs($P-$PS.en) -gt [Math]::Abs($PS.en-$PS.stop)){L '- 现价已离进场点超过 1 倍止损距离，别追，等下一次'}}
if($Sym -eq 'SI'){L '- 回测 11/27–12/11：21 次信号，按 2 倍盈亏比 8 胜 13 负（胜率 38%，打平要 33%），略有优势；样本只有两周，配合 ④ 压力位和 ⑦ 订单块使用'}else{L '- 原油未单独回测，规则沿用白银'}
L ''
L '**①c 15分布林收口突破**'
if($SQB){$isUp=$SQB.dir -gt 0;$vr=Get-VR $SQB.t 15
  L ("- **收口向{0}突破**（{1}）：带宽缩到 {2}% 后，一根大{3}线收 {4}，突破箱体 {5}–{6}{7}" -f $(if($isUp){'上'}else{'下'}),$SQB.t.Substring(5,11),(F2 $SQB.bw),$(if($isUp){'阳'}else{'阴'}),(F3 $SQB.en),(F2 $SQB.lo),(F2 $SQB.hi),$(if([double]::IsNaN($vr)){''}else{'，量比 {0:0.0}' -f $vr}))
  L ("- 进场 {0} · 止损 {1}（箱体{2}外）· 2 倍目标 {3}" -f (F3 $SQB.en),(F3 $SQB.stop),$(if($isUp){'下沿'}else{'上沿'}),(F3 $SQB.tg))
  $qz=if($isUp){Get-TgtUp $SQB.en}else{Get-TgtDn $SQB.en};if($qz){L ("- 前方最近的强{0}：{1}（{2}），到这里先止盈一部分" -f $(if($isUp){'压力'}else{'支撑'}),(Zone $qz),(($qz.labs|Select-Object -First 2) -join '、'))}
  if($big -ne 0 -and $big -ne $SQB.dir){L ("- 方向与大周期（{0}）相反，是反弹单：到压力位止盈，别拿着等反转" -f (DirTxt $big))}elseif($big -eq $SQB.dir){L '- 方向与大周期一致，可以拿得更久'}
  if(($isUp -and $P -lt $SQB.hi) -or (-not $isUp -and $P -gt $SQB.lo)){L ("- 现价 {0} 已回到箱体内，突破存疑；收盘跌破止损就离场" -f (F3 $P))}}
elseif($sqNow){L ("- 15分正在极度收口（带宽 {0}%），箱体 {1}–{2}。等破局K线：大阳线收上轨之上看多，大阴线收下轨之下看空，箱体里不猜方向" -f (F2 $IND.K15.bw[$n15]),(F2 $bxl),(F2 $bxh))}
else{L '- 近 2 小时没有收口突破，15 分也没在极度收口'}
if($Sym -eq 'SI'){L '- 回测 11/26–12/11：10 次，按 2 倍盈亏比 6 胜 4 负（12/11 14:45 那单就是其中一次）'}
L ''
L '**② 大势**'
L ("- 日线：{0}；{1}；MACD {2}" -f $dTrend,$dShort,$(if($DY.dif[$nD] -ge 0){'在零轴上方'}else{'在零轴下方'}))
L ("- 240分：{0}；{1}" -f $h240,$h240m)
L ''
L ('**③ 道氏结构（{0}美元波段）**' -f (2*$U))
L ("- 低点：{0}；高点：{1}" -f $lowTxt,$highTxt)
L ("- {0}。多头结构底线 {1}" -f $dow,(F3 $lastLow))
L ''
L '**④ 压力 / 支撑**'
for($i=[Math]::Min(2,$resi.Count-1);$i -ge 0;$i--){L ("- 压{0} {1}：{2}" -f ($i+1),(Zone $resi[$i]),(($resi[$i].labs|Select-Object -First 3) -join '、'))}
L ("- **现价 {0}**" -f (F3 $P))
for($i=0;$i -lt [Math]::Min(3,$sup.Count);$i++){L ("- 撑{0} {1}：{2}" -f ($i+1),(Zone $sup[$i]),(($sup[$i].labs|Select-Object -First 3) -join '、'))}
L ''
L '**⑤ 均值回归 / 变盘**'
L ("- {0}（15分%B {1:0}，60分%B {2:0}）" -f $mrTxt,$pb15,$pb60)
L ("- {0}" -f $sq)
L ''
L '**⑥ 盈亏比 ≥ 2 检查**'
foreach($x in $rr){L ("- {0}" -f $x)}
if(-not @($rr|Where-Object{$_ -match '✅'}).Count){L '- 当前没有满足 2 倍盈亏比的位置，按规则观望'}
L ''
L '**⑦ 订单块 / 缺口 / 诱多诱空**'
function ZTxt($z){"{0}{1}{2} {3}–{4}（{5}）" -f $z.tf,$(if($z.dir -gt 0){'看涨'}else{'看跌'}),$z.kind,(F2 $z.lo),(F2 $z.hi),$z.t.Substring(5,11)}
$zUp=@($ZN|Where-Object{$_.lo -gt $P}|Sort-Object lo|Select-Object -First 3)
$zIn=@($ZN|Where-Object{$_.lo -le $P -and $_.hi -ge $P})
$zDn=@($ZN|Where-Object{$_.hi -lt $P}|Sort-Object hi -Descending|Select-Object -First 3)
if($zUp.Count){L ('- 上方：'+(($zUp|ForEach-Object{ZTxt $_}) -join '；'))}
if($zIn.Count){L ('- 现价所在：'+(($zIn|ForEach-Object{ZTxt $_}) -join '；'))}
if($zDn.Count){L ('- 下方：'+(($zDn|ForEach-Object{ZTxt $_}) -join '；'))}
if(-not $ZN.Count){L ('- 现价 {0} 美元内没有未失效的 OB / FVG' -f (3*$U))}
# OB 与同向 FVG 重合 = 重点区
$ov=@();foreach($o in @($ZN|Where-Object{$_.kind -eq 'OB'})){foreach($f in @($ZN|Where-Object{$_.kind -eq 'FVG' -and $_.dir -eq $o.dir})){$a=[Math]::Max($o.lo,$f.lo);$c=[Math]::Min($o.hi,$f.hi);if($c-$a -ge 0.05*$U){$ov+=[pscustomobject]@{dir=$o.dir;lo=$a;hi=$c;ob=$o}}}}
$ov=@($ov|Group-Object{"$($_.ob.tf)$($_.ob.t)$($_.dir)"}|ForEach-Object{[pscustomobject]@{dir=$_.Group[0].dir;lo=($_.Group|Measure-Object lo -Minimum).Minimum;hi=($_.Group|Measure-Object hi -Maximum).Maximum;ob=$_.Group[0].ob}})
$ov=@($ov|Sort-Object{[Math]::Abs(($_.lo+$_.hi)/2-$P)}|Select-Object -First 2)
foreach($x in $ov){if($x.dir -gt 0){L ("- 重点做多区：{0}–{1}（{2}看涨OB与FVG重合）。回踩到这里且 15 分止跌才考虑，止损放 OB 下沿 {3} 之下；收盘跌破即逻辑失效" -f (F2 $x.lo),(F2 $x.hi),$x.ob.tf,(F2 $x.ob.lo))}else{L ("- 重点做空区：{0}–{1}（{2}看跌OB与FVG重合）。反弹到这里且 15 分受阻才考虑，止损放 OB 上沿 {3} 之上；收盘站上即逻辑失效" -f (F2 $x.lo),(F2 $x.hi),$x.ob.tf,(F2 $x.ob.hi))}}
$trs=@($TR|Sort-Object age|Select-Object -First 3)
foreach($t in $trs){$vr=Get-VR $t.t $(if($t.tf -eq '60分'){60}else{15});$vt=if([double]::IsNaN($vr)){'量：无数据'}elseif($vr -lt 1){"量比 {0:0.0}，缩量" -f $vr}else{"量比 {0:0.0}，放量" -f $vr}
  if($t.dir -gt 0){L ("- **疑似诱多**（{0}，{1}）：冲破前高 {2} 到 {3} 后收回，{4}。前高之上的追多盘被套，留意回落" -f $t.tf,$t.t.Substring(5,11),(F3 $t.lvl),(F3 $t.ext),$vt)}
  else{L ("- **疑似诱空**（{0}，{1}）：跌破前低 {2} 到 {3} 后收回，{4}。前低之下的追空盘被套，留意反弹" -f $t.tf,$t.t.Substring(5,11),(F3 $t.lvl),(F3 $t.ext),$vt)}}
if(-not $trs.Count){L '- 近期没有诱多 / 诱空形态'}
$lastH=$B.K60[$n60].t;$lvr=Get-VR $lastH 60
if(-not [double]::IsNaN($lvr)){L ("- 最近一小时量比 {0:0.0}（Yahoo {1} 小时量，对前 20 小时均量；亚洲时段天然偏低）" -f $lvr,$INS.yh)}
L ''
L '_规则自动生成的技术描述，不构成投资建议。_'
$body=$sb.ToString()
[IO.File]::WriteAllText($ReportPath,"# $title`r`n`r`n$body",[Text.UTF8Encoding]::new($true))
@{res=$res;time=$qt;big=$big;sqb=$(if($SQB){$SQB.t}elseif($state){[string]$state.sqb}else{''});psig=$(if($PS){$PS.t}elseif($state){[string]$state.psig}else{''})}|ConvertTo-Json|Set-Content -Path $StatePath -Encoding UTF8

# ---------------- 推送 ----------------
if($DryRun){Write-Log "DryRun：已生成报告 $title";Write-Output $title;Write-Output $body;exit 0}
if($env:PUSHPLUS_TOKEN -or $env:SERVERCHAN_SENDKEY){
  $cfg=[pscustomobject]@{pushplus_token=$env:PUSHPLUS_TOKEN;serverchan_sendkey=$env:SERVERCHAN_SENDKEY}
}else{
  if(-not (Test-Path $CfgPath)){Write-Log '缺少 push_config.json，未推送';exit 1}
  $cfg=Get-Content $CfgPath -Raw -Encoding UTF8|ConvertFrom-Json
}
$sent=$false
if($cfg.pushplus_token){
  $json=@{token=$cfg.pushplus_token;title=$title;content=$body;template='markdown'}|ConvertTo-Json -Compress
  $r=Invoke-RestMethod -Uri 'https://www.pushplus.plus/send' -Method Post -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($json)) -TimeoutSec 30
  Write-Log ("PushPlus：code={0} msg={1} | {2}" -f $r.code,$r.msg,$title);$sent=$true}
if($cfg.serverchan_sendkey){
  $form="title="+[Uri]::EscapeDataString($title)+"&desp="+[Uri]::EscapeDataString($body)
  $r=Invoke-RestMethod -Uri ("https://sctapi.ftqq.com/{0}.send" -f $cfg.serverchan_sendkey) -Method Post -ContentType 'application/x-www-form-urlencoded; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($form)) -TimeoutSec 30
  Write-Log ("Server酱：code={0} | {1}" -f $r.code,$title);$sent=$true}
if(-not $sent){Write-Log 'push_config.json 里没有填写令牌，未推送'}
}catch{Write-Log ('出错：'+$_.Exception.Message+' @ 行 '+$_.InvocationInfo.ScriptLineNumber);exit 1}
