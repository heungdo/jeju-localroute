$ErrorActionPreference = 'Stop'
. 'C:\Users\user\AppData\Local\Temp\claude\s\359619763661\scratchpad\helpers.ps1'
$outDir = 'C:\Users\user\Desktop\부트캠프3기 양승조\002 1일차 - 기획\카드뉴스'
$photoDir = 'C:\Users\user\AppData\Local\Temp\claude\s\359619763661\scratchpad\photos'
$qrDir = 'C:\Users\user\AppData\Local\Temp\claude\s\359619763661\scratchpad\qr'
New-Item -ItemType Directory -Force $outDir | Out-Null
Get-ChildItem $outDir -Filter 'card-*.png' -ErrorAction SilentlyContinue | Remove-Item -Force

$W = 810; $H = 1012.5; $M = 60; $CW = $W - 2 * $M

function Add-Photo($s, $file, $x, $y, $w, $h, $vb = 0.5) {
  $pic = $s.Shapes.AddPicture($file, 0, -1, $x, $y, -1, -1)
  $pic.LockAspectRatio = 0; $pic.ScaleHeight(1, -1); $pic.ScaleWidth(1, -1)
  $pw = $pic.Width; $picH = $pic.Height; $r = $w / $h
  if ($pw / $picH -gt $r) { $cut = $pw - $picH * $r; $pic.PictureFormat.CropLeft = $cut / 2; $pic.PictureFormat.CropRight = $cut / 2 }
  else { $cut = $picH - $pw / $r; $pic.PictureFormat.CropTop = $cut * $vb; $pic.PictureFormat.CropBottom = $cut * (1 - $vb) }
  $pic.LockAspectRatio = -1; $pic.Width = [single]$w; $pic.Left = [single]$x; $pic.Top = [single]$y
  return $pic
}
function New-Card($bg) {
  $s = $pres.Slides.Add($pres.Slides.Count + 1, 12)
  $null = Add-Box $s 0 0 $W $H $bg
  return $s
}
function Page($s, $n, $color) { $null = T $s ("" + $n + ' / 9') ($W - $M - 80) ($H - 44) 80 16 13 $color $false 3 }
function Brand($s, $color) { $null = T $s '제주 로컬루트' $M 44 300 20 15 $color $true }

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
trap { Write-Output ("build error: " + $_.Exception.Message + " @ " + $_.InvocationInfo.ScriptLineNumber); try { $pres.Close() } catch {}; try { $pp.Quit() } catch {}; break }
$pres.PageSetup.SlideWidth = $W
$pres.PageSetup.SlideHeight = $H

# ---------- 1. Cover ----------
$s = New-Card $BASALT
$null = Add-Photo $s (Join-Path $photoDir 'gamgyul.jpg') 0 0 $W 540
$null = RT $s $M 44 170 40 $BASALT '제주 로컬루트' 15 $WHITE 5
$null = T $s '도민이 가는 제주' $M 590 $CW 30 24 $ORANGE $true
$null = T $s "웨이팅 말고,`r도민 단골집으로" $M 630 $CW 150 54 $WHITE $true
$null = T $s '로컬맛집과 명소를, 이동 30분 이내 하루 코스로' $M 800 $CW 30 22 'C9D6D4'
$null = L $s $M 900 ($M + 300) 900 '4A5B5F' 2
for ($i = 0; $i -lt 4; $i++) { $f = $SEA; if ($i -eq 3) { $f = $ORANGE }; $null = RT $s ($M - 11 + $i * 100) 889 22 22 $f '' 8 $WHITE }
$null = T $s '넘겨 보기  →' ($W - $M - 200) 892 200 20 17 $WHITE $true 3
$null = T $s '사진: Korea.net / KOCIS, CC BY-SA 2.0, Wikimedia Commons' $M 516 500 14 10 'F2F2F2'

# ---------- 2. Problem ----------
$s = New-Card $WHITE
Brand $s $SEA
$null = T $s '제주 여행, 이런 적 있죠?' $M 120 $CW 30 24 $ORANGE $true
$null = T $s "유명 맛집 찾다가`r하루가 다 갔다" $M 160 $CW 140 50 $BASALT $true
$pr = @(@('1시간 웨이팅', '검색 상위는 관광객으로 가득한 맛집뿐'), @('꼬이는 동선', '동쪽 맛집, 서쪽 명소… 이동만 반나절'), @('문 닫힌 가게', '브레이크타임·휴무일을 몰라 헛걸음'))
for ($i = 0; $i -lt 3; $i++) {
  $y = 360 + $i * 180
  $null = Add-Box $s $M $y $CW 156 $LIGHT 5
  $null = RT $s ($M + 30) ($y + 48) 60 60 $ORANGE ("" + ($i + 1)) 26 $WHITE
  $null = T $s $pr[$i][0] ($M + 116) ($y + 40) 500 34 28 $BASALT $true
  $null = T $s $pr[$i][1] ($M + 116) ($y + 86) 500 30 19 $MUTED
}
Page $s 2 $MUTED

# ---------- 3. Local criteria ----------
$s = New-Card $SEA
Brand $s $WHITE
$null = T $s '그래서 만들었어요' $M 120 $CW 30 24 'FFC48C' $true
$null = T $s "도민 기준으로 고른`r로컬만 담았어요" $M 160 $CW 140 50 $WHITE $true
$cr = @(@('도민 단골', "동네 주민이 가는 집,`r10년 넘은 노포"), @('체인점 제외', "프랜차이즈와`r대형 관광식당은 빼요"), @('향토·제철', "몸국, 각재기국,`r겨울 방어"), @('관광버스 밖', "단체 코스 밖의`r마을·오름·해안"))
for ($i = 0; $i -lt 4; $i++) {
  $col = $i % 2; $row = [math]::Floor($i / 2)
  $x = $M + $col * 352; $y = 360 + $row * 250
  $null = Add-Box $s $x $y 338 230 '237A7E' 5
  $null = RT $s ($x + 28) ($y + 28) 48 48 $WHITE ("" + ($i + 1)) 22 $SEA
  $null = T $s $cr[$i][0] ($x + 28) ($y + 96) 290 34 28 $WHITE $true
  $null = T $s $cr[$i][1] ($x + 28) ($y + 140) 290 70 19 'D8ECEA'
}
$null = RT $s $M 880 $CW 60 $WHITE '4가지 중 2개 이상 충족한 곳만 등록해요' 21 $SEA 5
Page $s 3 'D8ECEA'

# ---------- 4. How it works ----------
$s = New-Card $WHITE
Brand $s $SEA
$null = T $s '이렇게 써요' $M 120 $CW 30 24 $ORANGE $true
$null = T $s "취향만 고르면`r하루 코스 완성" $M 160 $CW 140 50 $BASALT $true
$st = @(@('취향 고르기', '권역, 누구와, 렌터카·버스, 여행 날짜'), @('AI가 코스 짜기', "검증한 로컬 장소 중에서 4~5곳,`r장소 사이 이동은 30분 이내"), @('지도로 확인', "동선과 추천 이유를 한눈에,`r마음에 안 들면 장소 교체"))
$null = L $s ($M + 36) 420 ($M + 36) 820 $GRID 3
for ($i = 0; $i -lt 3; $i++) {
  $y = 380 + $i * 190
  $f = $SEA; if ($i -eq 2) { $f = $ORANGE }
  $null = RT $s $M $y 72 72 $f ("" + ($i + 1)) 30 $WHITE
  $null = T $s $st[$i][0] ($M + 104) ($y + 4) 560 36 30 $BASALT $true
  $null = T $s $st[$i][1] ($M + 104) ($y + 50) 560 70 20 $MUTED
}
$chips = @('#혼밥OK', '#웨이팅적음', '#일몰명소')
$cx = $M
foreach ($c in $chips) { $null = RT $s $cx 900 180 46 $TINT $c 18 $SEA 5; $cx += 196 }
Page $s 4 $MUTED

# ---------- 5. Course example ----------
$s = New-Card $LIGHT
Brand $s $SEA
$null = T $s '코스 예시 · 서부' $M 120 $CW 30 24 $ORANGE $true
$null = T $s "오름에서 시작해`r흑돼지로 끝나는 하루" $M 160 $CW 140 50 $BASALT $true
$cs = @(@('09:30', '금오름', '분화구 호수가 있는 오름'), @('12:00', '한림칼국수', '보말칼국수 한 그릇'), @('16:30', '신창풍차해안도로', '풍차 사이로 지는 해'), @('18:30', '명리동식당', '흑돼지 구이로 마무리'))
$null = Add-Box $s $M 345 $CW 560 $WHITE 5
$null = L $s ($M + 150) 400 ($M + 150) 790 $GRID 3
for ($i = 0; $i -lt 4; $i++) {
  $y = 380 + $i * 130
  $null = T $s $cs[$i][0] ($M + 30) ($y + 8) 100 30 24 $ORANGE $true
  $f = $SEA; if ($i -eq 3) { $f = $ORANGE }
  $null = RT $s ($M + 138) ($y + 10) 24 24 $f '' 8 $WHITE
  $null = T $s $cs[$i][1] ($M + 186) ($y + 2) 460 36 28 $BASALT $true
  $null = T $s $cs[$i][2] ($M + 186) ($y + 44) 460 28 19 $MUTED
  if ($i -lt 3) { $null = T $s '차로 30분 이내' ($M + 186) ($y + 88) 300 20 14 $SEA $true }
}
$null = T $s '이동 시간은 거리로 잡은 예상치예요 · 영업시간은 방문 전 확인' $M 924 $CW 20 15 $MUTED
Page $s 5 $MUTED

# ---------- 6. Six courses ----------
$s = New-Card $BASALT
Brand $s $WHITE
$null = T $s '제주 한 바퀴' $M 120 $CW 30 24 $ORANGE $true
$null = T $s "권역마다 하나,`r하루 코스 6개" $M 160 $CW 140 50 $WHITE $true
$six = @(@('제주시', '앞뱅디식당 → 사라봉 → 신설오름'), @('동부', '오조해녀의집 → 다랑쉬오름 → 해녀촌'), @('남동부', '따라비오름 → 춘자멸치국수 → 큰엉 → 공천포식당'), @('서귀포', '소천지 → 삼보식당 → 네거리식당'), @('남서부', '덕승식당 → 알뜨르비행장 → 부두식당'), @('서부', '금오름 → 한림칼국수 → 신창풍차 → 명리동식당'))
for ($i = 0; $i -lt 6; $i++) {
  $y = 350 + $i * 98
  $null = Add-Box $s $M $y $CW 84 '2A3A3F' 5
  $f = $SEA; if ($i % 2 -eq 1) { $f = $ORANGE }
  $null = RT $s ($M + 20) ($y + 21) 110 42 $f $six[$i][0] 18 $WHITE 5
  $null = T $s $six[$i][1] ($M + 150) ($y + 30) 520 26 18 'E6EEEC'
}
$null = T $s '맛집 12곳 + 명소 8곳, 모두 카카오맵·구글 리뷰를 직접 확인했어요' $M 950 600 20 15 '9FB0AE'
Page $s 6 '9FB0AE'

# ---------- 7. December season ----------
$s = New-Card $WHITE
$null = Add-Photo $s (Join-Path $photoDir 'bangeo.jpg') 0 0 $W 500 0.35
$null = RT $s $M 44 170 40 $BASALT '제주 로컬루트' 15 $WHITE 5
$null = T $s '사진: くろふね, CC BY 4.0, Wikimedia Commons' $M 476 500 14 10 'F2F2F2'
$null = T $s '12월, 지금 제주는' $M 540 $CW 30 24 $ORANGE $true
$null = T $s '방어가 제철' $M 578 $CW 70 56 $BASALT $true
$null = T $s "겨울 방어는 모슬포에서.`r코스 5의 마지막은 부두식당 방어회예요." $M 670 470 80 20 $MUTED
$null = T $s '같이 제철인 것' $M 790 400 24 17 $SEA $true
$cx = $M
foreach ($c in @('옥돔', '노지 감귤', '한라봉')) { $null = RT $s $cx 822 128 46 $TINT $c 18 $SEA 5; $cx += 140 }
$null = Add-Box $s 560 650 190 230 $LIGHT 5
$null = $s.Shapes.AddPicture((Join-Path $qrDir 'budu.png'), 0, -1, 585, 668, 140, 140)
$null = T $s "부두식당`r카카오맵" 560 818 190 50 15 $BASALT $true 2
Page $s 7 $MUTED

# ---------- 8. QR collection ----------
$s = New-Card $WHITE
Brand $s $SEA
$null = T $s '저장해 두면 편해요' $M 120 $CW 30 24 $ORANGE $true
$null = T $s "맛집 12곳,`rQR로 카카오맵 바로" $M 160 $CW 140 50 $BASALT $true
$qs = @(@('apbaengdi', '앞뱅디식당'), @('sinseol', '신설오름'), @('ojo', '오조해녀의집'), @('haenyeochon', '해녀촌'), @('chunja', '춘자멸치국수'), @('gongcheonpo', '공천포식당'), @('sambo', '삼보식당'), @('negeori', '네거리식당'), @('deokseung', '덕승식당'), @('budu', '부두식당'), @('hallim', '한림칼국수'), @('myeongni', '명리동식당'))
$colW = $CW / 4
for ($i = 0; $i -lt 12; $i++) {
  $col = $i % 4; $row = [math]::Floor($i / 4)
  $x = $M + $col * $colW; $y = 340 + $row * 196
  $null = Add-Box $s ($x + 6) $y ($colW - 12) 184 $LIGHT 5
  $null = $s.Shapes.AddPicture((Join-Path $qrDir ($qs[$i][0] + '.png')), 0, -1, ($x + ($colW - 128) / 2), ($y + 10), 128, 128)
  $null = T $s $qs[$i][1] ($x + 6) ($y + 146) ($colW - 12) 24 16 $BASALT $true 2
}
$null = T $s 'PC에서 보면 폰 카메라로 바로 찍을 수 있어요 · 영업시간은 방문 전 확인' $M 940 $CW 20 15 $MUTED
Page $s 8 $MUTED

# ---------- 9. Closing ----------
$s = New-Card $BASALT
$null = T $s '출시 준비 중' $M 200 $CW 30 24 $ORANGE $true
$null = T $s '제주 로컬루트' $M 240 $CW 90 66 $WHITE $true
$null = T $s "도민의 하루를`r여행자의 하루로" $M 350 $CW 120 40 'C9D6D4' $true
$null = L $s ($M + 30) 560 ($M + 630) 560 '4A5B5F' 2
$stops = @('맛집', '명소', '카페', '저녁')
for ($i = 0; $i -lt 4; $i++) {
  $f = $SEA; if ($i -eq 3) { $f = $ORANGE }
  $null = RT $s ($M + $i * 200) 530 60 60 $f '' 8 $WHITE
  $null = T $s $stops[$i] ($M - 20 + $i * 200) 604 100 24 18 'C9D6D4' $true 2
}
$null = RT $s $M 740 335 76 $ORANGE '저장해 두기' 24 $WHITE 5
$null = RT $s ($M + 355) 740 335 76 '2A3A3F' '같이 갈 사람 태그하기' 22 $WHITE 5
$null = T $s '제주 콘텐츠 AI 부트캠프 프로젝트' $M 900 $CW 20 15 '9FB0AE'
Page $s 9 '9FB0AE'

for ($i = 1; $i -le $pres.Slides.Count; $i++) { $pres.Slides.Item($i).Export(("{0}\card-{1:D2}.png" -f $outDir, $i), 'PNG', 1080, 1350) }
Write-Output ("exported " + $pres.Slides.Count + " cards")
$pres.Close()
$pp.Quit()
