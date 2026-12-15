$ErrorActionPreference = 'Stop'
$outPath = 'C:\Users\user\Desktop\부트캠프3기 양승조\002 1일차 - 기획\제주_로컬루트_기획안.pptx'
$pngDir = 'C:\Users\user\AppData\Local\Temp\claude\s\359619763661\scratchpad\slides'
New-Item -ItemType Directory -Force $pngDir | Out-Null
Get-ChildItem $pngDir -Filter *.png -ErrorAction SilentlyContinue | Remove-Item -Force

$FONT = '맑은 고딕'
$BASALT = '1E2B2F'; $SEA = '1B6F73'; $ORANGE = 'E8771A'; $LIGHT = 'EEF3F2'; $TINT = 'DCEBEA'
$MUTED = '5E6B6E'; $WHITE = 'FFFFFF'; $GRID = 'D3DCDB'

function C([string]$hex) { [int]([Convert]::ToInt32($hex.Substring(0,2),16) + 256*[Convert]::ToInt32($hex.Substring(2,2),16) + 65536*[Convert]::ToInt32($hex.Substring(4,2),16)) }

function Set-Font($r, $size, $color, $bold) {
  $r.Font.Name = $FONT; $r.Font.NameFarEast = $FONT; $r.Font.Size = $size
  $r.Font.Color.RGB = (C $color); if ($bold) { $r.Font.Bold = -1 } else { $r.Font.Bold = 0 }
}

function Measure-Kr([string]$str, $size) {
  $sum = 0.0
  foreach ($ch in $str.ToCharArray()) {
    $c = [int]$ch
    if (($c -ge 0xAC00 -and $c -le 0xD7A3) -or ($c -ge 0x3130 -and $c -le 0x318F)) { $sum += $size * 0.97 }
    elseif ($ch -eq ' ') { $sum += $size * 0.3 }
    else { $sum += $size * 0.55 }
  }
  return $sum
}
function Wrap-Kr([string]$text, $width, $size) {
  $paras = @()
  foreach ($para in ($text -split "`r")) {
    $lines = @(); $cur = ''
    foreach ($wd in ($para -split ' ')) {
      if ($cur -eq '') { $cand = $wd } else { $cand = $cur + ' ' + $wd }
      if ($cur -eq '' -or (Measure-Kr $cand $size) -le $width) { $cur = $cand } else { $lines += $cur; $cur = $wd }
    }
    $lines += $cur
    $paras += ($lines -join [string][char]11)
  }
  return ($paras -join "`r")
}

function T($s, [string]$text, $l, $t, $w, $h, $size = 14, $color = $BASALT, $bold = $false, $align = 1, $anchor = 1) {
  $b = $s.Shapes.AddTextbox(1, $l, $t, $w, $h)
  $tf = $b.TextFrame; $tf.WordWrap = -1; $tf.AutoSize = 0
  $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
  $tf.VerticalAnchor = $anchor
  $r = $tf.TextRange; $r.Text = (Wrap-Kr $text $w $size)
  Set-Font $r $size $color $bold
  $r.ParagraphFormat.Alignment = $align
  $r.ParagraphFormat.SpaceAfter = 2
  $r.ParagraphFormat.WordWrap = -1
  return $b
}

function Add-Box($s, $l, $t, $w, $h, $fill, $shape = 1, $lineHex = $null) {
  $x = $s.Shapes.AddShape($shape, $l, $t, $w, $h)
  $x.Fill.Solid(); $x.Fill.ForeColor.RGB = (C $fill)
  if ($lineHex) { $x.Line.ForeColor.RGB = (C $lineHex); $x.Line.Weight = [single]1 } else { $x.Line.Visible = 0 }
  $x.Shadow.Visible = 0
  if ($shape -eq 5) { $x.Adjustments.Item(1) = 0.08 }
  return $x
}

# Shape with centered text inside (number circles, chips, chevrons)
function RT($s, $l, $t, $w, $h, $fill, [string]$text, $size, $color, $shape = 9, $bold = $true) {
  $x = Add-Box $s $l $t $w $h $fill $shape
  $tf = $x.TextFrame; $tf.MarginLeft = 2; $tf.MarginRight = 2; $tf.MarginTop = 0; $tf.MarginBottom = 0
  $tf.WordWrap = -1; $tf.VerticalAnchor = 3
  $r = $tf.TextRange; $r.Text = (Wrap-Kr $text ($w - 6) $size); Set-Font $r $size $color $bold
  $r.ParagraphFormat.Alignment = 2
  return $x
}

function L($s, $x1, $y1, $x2, $y2, $color, $weight = 1, $arrow = $false) {
  $ln = $s.Shapes.AddLine($x1, $y1, $x2, $y2)
  $ln.Line.ForeColor.RGB = (C $color); $ln.Line.Weight = [single]$weight
  if ($arrow) { $ln.Line.EndArrowheadStyle = 2 }
  return $ln
}

function Notes($s, [string]$text) { $s.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = $text }

$script:n = 0
function New-ContentSlide([string]$kicker, [string]$title) {
  $script:n++
  $s = $pres.Slides.Add($pres.Slides.Count + 1, 12)
  $null = T $s $kicker 48 30 864 18 12 $SEA $true
  $null = T $s $title 48 50 864 44 26 $BASALT $true 1 3
  $null = T $s ("" + $script:n) 872 510 40 14 10 '8A9699' $false 3
  return $s
}

function Tbl($s, $data, $l, $t, $w, $colW, $rowH, $size, $hiCol = 0) {
  $rows = $data.Count; $cols = $data[0].Count
  $sh = $s.Shapes.AddTable($rows, $cols, $l, $t, $w, $rows * $rowH)
  $tb = $sh.Table
  for ($c = 1; $c -le $cols; $c++) { $tb.Columns.Item($c).Width = $colW[$c - 1] }
  for ($r = 1; $r -le $rows; $r++) {
    for ($c = 1; $c -le $cols; $c++) {
      $cell = $tb.Cell($r, $c)
      $cell.Shape.Fill.Solid()
      if ($r -eq 1) { $fill = $SEA } elseif ($hiCol -eq $c) { $fill = $TINT } elseif ($r % 2 -eq 0) { $fill = $WHITE } else { $fill = $LIGHT }
      $cell.Shape.Fill.ForeColor.RGB = (C $fill)
      $tf = $cell.Shape.TextFrame
      $tf.MarginLeft = 8; $tf.MarginRight = 6; $tf.MarginTop = 3; $tf.MarginBottom = 3; $tf.VerticalAnchor = 3
      $tr = $tf.TextRange; $tr.Text = (Wrap-Kr ([string]$data[$r - 1][$c - 1]) ($colW[$c - 1] - 16) $size)
      if ($r -eq 1) { Set-Font $tr $size $WHITE $true } else { Set-Font $tr $size $BASALT ($hiCol -eq $c) }
    }
    $tb.Rows.Item($r).Height = $rowH
  }
  return $sh
}

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
trap { Write-Output ("build error: " + $_.Exception.Message + " @ " + $_.InvocationInfo.ScriptLineNumber); try { $pres.Close() } catch {}; try { $pp.Quit() } catch {}; break }
$pres.PageSetup.SlideWidth = 960
$pres.PageSetup.SlideHeight = 540

# ---------- 1. Cover ----------
$s = $pres.Slides.Add(1, 12); $script:n++
$null = Add-Box $s 0 0 960 540 $BASALT
$null = T $s '제주 콘텐츠 AI 부트캠프 · 프로젝트 기획안' 64 150 700 20 14 $ORANGE $true
$null = T $s '제주 로컬루트' 64 178 800 76 54 $WHITE $true
$null = T $s '도민이 가는 로컬맛집과 명소를, 시간 낭비 없는 하루 코스로' 64 262 800 30 20 'C9D6D4' $false
# route motif: four stops joined by a line
$null = L $s 640 420 880 420 '4A5B5F' 2
$xs = @(640, 720, 800, 880)
for ($i = 0; $i -lt 4; $i++) { $f = $SEA; if ($i -eq 3) { $f = $ORANGE }; $null = RT $s ($xs[$i] - 14) 406 28 28 $f ("" + ($i + 1)) 12 $WHITE }
$null = T $s '2026년 12월' 64 440 300 18 13 '9FB0AE' $false
Notes $s '제주 로컬루트는 도민이 실제로 가는 로컬맛집과 명소를 이동 시간 낭비 없는 하루 코스로 AI가 추천해 주는 웹앱입니다.'

# ---------- 2. At a glance ----------
$s = New-ContentSlide '프로젝트 한눈에' '도민이 가는 20곳을 권역별 하루 코스 6개로 묶는다'
$stats = @(@('6', '권역', '제주 전역을 6개 권역으로'), @('20', '로컬 장소', '맛집 12 · 명소 8'), @('6', '하루 코스', '권역마다 하나씩'), @('30분', '최대 이동', '장소 간 렌터카 기준'))
for ($i = 0; $i -lt 4; $i++) {
  $x = 48 + $i * 222
  $null = Add-Box $s $x 130 198 210 $LIGHT 5
  $null = T $s $stats[$i][0] ($x + 20) 150 158 80 54 $SEA $true
  $null = T $s $stats[$i][1] ($x + 20) 236 158 24 18 $BASALT $true
  $null = T $s $stats[$i][2] ($x + 20) 266 158 40 13 $MUTED
}
$null = T $s '제주를 권역별로 나누고, 권역마다 로컬맛집과 명소를 이동 30분 이내의 하루 코스로 AI가 추천합니다. 타깃은 2030 혼행·커플 여행자입니다.' 48 380 864 50 16 $BASALT
Notes $s '숫자 네 개로 프로젝트를 요약합니다. 6개 권역, 조사한 로컬 장소 20곳, 하루 코스 6개, 장소 간 이동 최대 30분.'

# ---------- 3. Problem ----------
$s = New-ContentSlide '문제 정의' '검색 상위 맛집만으로는 제주다운 하루를 보내기 어렵다'
$probs = @(@('웨이팅 긴 관광객 맛집', '검색 상위는 광고·관광객 위주라 제주다운 경험이 부족합니다'), @('꼬이는 동선', '맛집과 명소를 따로 찾다 보니 이동에만 반나절을 씁니다'), @('헛걸음', '브레이크타임·휴무일을 놓쳐 문 닫힌 가게 앞에서 돌아섭니다'))
for ($i = 0; $i -lt 3; $i++) {
  $x = 48 + $i * 296
  $null = Add-Box $s $x 126 272 220 $LIGHT 5
  $null = RT $s ($x + 20) 146 40 40 $ORANGE ("" + ($i + 1)) 18 $WHITE
  $null = T $s $probs[$i][0] ($x + 20) 202 232 26 19 $BASALT $true
  $null = T $s $probs[$i][1] ($x + 20) 238 232 80 15 $MUTED
}
$null = RT $s 48 384 864 70 $SEA '해결: 도민 기준으로 고른 장소를, 이동 30분 이내 하루 코스로 묶어 AI가 추천합니다' 18 $WHITE 5
Notes $s '여행자가 겪는 세 가지 문제와, 그 해결 방향을 한 문장으로 보여 줍니다.'

# ---------- 4. Target ----------
$s = New-ContentSlide '타깃 사용자' '2030 혼행·커플 여행자가 주 타깃이다'
$ps = @(
  @('혼', '혼행 직장인 (29세)', '2박 3일, 대중교통 위주', '혼밥 편한 로컬식당, 버스로 닿는 코스', '2인 이상 메뉴, 긴 배차 간격'),
  @('커', '커플 여행자 (26·27세)', '3박 4일, 렌터카', '분위기 좋은 로컬맛집과 사진 스팟', '광고 맛집, 오래 기다리는 웨이팅'),
  @('재', '재방문 여행자 (33세)', '제주 3회 이상 방문', '유명 관광지 말고 새로운 동네', '매번 같은 추천 목록'))
for ($i = 0; $i -lt 3; $i++) {
  $x = 48 + $i * 296; $p = $ps[$i]
  $null = Add-Box $s $x 120 272 310 $LIGHT 5
  $null = RT $s ($x + 20) 140 48 48 $SEA $p[0] 20 $WHITE
  $null = T $s $p[1] ($x + 76) 143 190 24 16 $BASALT $true
  $null = T $s $p[2] ($x + 76) 168 190 20 13 $MUTED
  $null = T $s '원하는 것' ($x + 20) 214 232 18 13 $SEA $true
  $null = T $s $p[3] ($x + 20) 236 232 60 15 $BASALT
  $null = T $s '불편한 점' ($x + 20) 320 232 18 13 $ORANGE $true
  $null = T $s $p[4] ($x + 20) 342 232 60 15 $BASALT
}
Notes $s '세 명의 페르소나로 타깃을 구체화했습니다. 공통점은 웨이팅보다 진짜 제주를 원한다는 점입니다.'

# ---------- 5. Local criteria ----------
$s = New-ContentSlide '로컬 선정 기준과 권역' '4가지 기준 중 2개 이상을 충족해야 로컬로 등록한다'
$crit = @(@('도민 단골', '동네 주민 단골, 10년 이상 운영한 노포'), @('프랜차이즈 제외', '전국 체인점과 대형 관광식당은 제외'), @('향토·제철 음식', '고기국수, 몸국, 각재기국, 겨울 방어 등'), @('관광 동선 밖', '단체 관광버스 코스 밖의 마을·오름·해안'))
for ($i = 0; $i -lt 4; $i++) {
  $y = 124 + $i * 84
  $null = RT $s 48 $y 40 40 $SEA ("" + ($i + 1)) 17 $WHITE
  $null = T $s $crit[$i][0] 104 ($y + 1) 340 24 18 $BASALT $true
  $null = T $s $crit[$i][1] 104 ($y + 28) 340 40 14 $MUTED
}
$null = T $s '6개 권역' 500 120 412 22 16 $SEA $true
$regs = @(@('제주시 원도심', '일도·이도·삼도', '노포 국숫집, 재래시장'), @('동부', '조천·구좌·성산', '해녀 식당, 오름'), @('남동부', '표선·남원', '바닷가 마을'), @('서귀포', '서귀포 시내·중문', '올레시장, 해안 산책로'), @('남서부', '안덕·대정', '방어 포구 (모슬포)'), @('서부', '애월·한림·한경', '포구 횟집, 해안 일몰'))
for ($i = 0; $i -lt 6; $i++) {
  $col = $i % 2; $row = [math]::Floor($i / 2)
  $x = 500 + $col * 210; $y = 150 + $row * 104
  $null = Add-Box $s $x $y 198 92 $LIGHT 5
  $null = T $s $regs[$i][0] ($x + 14) ($y + 12) 170 22 16 $BASALT $true
  $null = T $s $regs[$i][1] ($x + 14) ($y + 38) 170 18 13 $MUTED
  $null = T $s $regs[$i][2] ($x + 14) ($y + 60) 170 18 13 $SEA
}
Notes $s '로컬의 기준을 네 가지로 정하고 두 개 이상 충족한 곳만 넣습니다. 권역은 하루 코스를 짜는 단위입니다.'

# ---------- 6. Flow and features ----------
$s = New-ContentSlide '핵심 기능' 'AI는 검증된 로컬 DB 안에서만 코스를 고른다'
$steps = @(@('취향 입력', "권역·동행·이동수단`r음식 취향·여행 날짜"), @('로컬 DB 필터', "로컬 기준 2개 이상`r영업·휴무일 확인"), @('AI 코스 생성', "5곳 순서 배치`r이동 30분 이내"), @('하루 코스 결과', "지도 동선 표시`r추천 이유 설명"))
for ($i = 0; $i -lt 4; $i++) {
  $x = 48 + $i * 226
  if ($i -eq 3) { $f = $SEA; $tc = $WHITE; $sc = 'D8ECEA' } else { $f = $LIGHT; $tc = $BASALT; $sc = $MUTED }
  $null = Add-Box $s $x 128 186 104 $f 5
  $null = T $s $steps[$i][0] ($x + 16) 142 154 24 18 $tc $true 2
  $null = T $s $steps[$i][1] ($x + 16) 174 154 44 13 $sc $false 2
  if ($i -lt 3) { $null = L $s ($x + 192) 180 ($x + 220) 180 $MUTED 1.5 $true }
}
# swap loop
$null = L $s 819 232 819 268 $MUTED 1.25
$null = L $s 819 268 593 268 $MUTED 1.25
$null = L $s 593 268 593 236 $MUTED 1.25 $true
$null = T $s '마음에 안 드는 장소는 교체 요청' 606 274 210 18 12 $MUTED $false 2
$null = T $s '필수 기능' 48 328 120 22 15 $SEA $true
$must = @('취향 입력', 'AI 코스 생성', '추천 이유 설명', '지도 동선 표시')
for ($i = 0; $i -lt 4; $i++) { $null = RT $s (170 + $i * 186) 322 170 36 $TINT $must[$i] 14 $BASALT 5 $true }
$null = T $s '선택 기능' 48 392 120 22 15 $ORANGE $true
$opt = @('장소 교체', '2030 태그 (혼밥·웨이팅·사진)', '코스 공유')
$ow = @(170, 300, 170); $ox = 170
for ($i = 0; $i -lt 3; $i++) { $null = RT $s $ox 386 $ow[$i] 36 $LIGHT $opt[$i] 14 $BASALT 5 $false; $ox += $ow[$i] + 16 }
Notes $s '사용 흐름은 네 단계입니다. AI는 우리가 검증한 장소 목록 안에서만 고르기 때문에 없는 가게를 지어내지 않습니다.'

# ---------- 7. Course rules ----------
$s = New-ContentSlide '하루 코스 규칙' '시간 낭비 없는 하루를 만드는 5가지 규칙'
$day = @('아침 식사', '명소', '점심', '카페·명소', '저녁')
for ($i = 0; $i -lt 5; $i++) {
  if ($i % 2 -eq 0) { $f = $ORANGE } else { $f = $SEA }
  $shp = 52; if ($i -eq 0) { $shp = 51 }
  $null = RT $s (48 + $i * 172) 118 176 50 $f $day[$i] 15 $WHITE $shp
}
$rules = @('순서는 아침 → 명소 → 점심 → 카페·명소 → 저녁으로 고정한다', '장소 간 이동은 렌터카 30분, 버스 40분 이내로 제한한다', '하루 코스는 한 권역 안에서 끝내고, 권역을 넘으면 이동을 1회로 줄인다', '브레이크타임·휴무일에 걸리는 식당은 후보에서 뺀다', '오름·해변 같은 야외 명소는 일몰·일출 시간에 맞춰 배치한다')
for ($i = 0; $i -lt 5; $i++) {
  $y = 196 + $i * 58
  $null = Add-Box $s 48 $y 864 48 $LIGHT 5
  $null = RT $s 62 ($y + 10) 28 28 $SEA ("" + ($i + 1)) 13 $WHITE
  $null = T $s $rules[$i] 104 ($y + 12) 790 24 15 $BASALT $false 1 3
}
Notes $s '코스는 이 다섯 가지 규칙으로 생성합니다. 규칙은 AI 프롬프트에 그대로 들어갑니다.'

# ---------- 8. Differentiation ----------
$s = New-ContentSlide '차별점' '유명한 곳이 아니라 도민이 어떤 순서로 가는지를 보여준다'
$d = @(@('구분', '일반 지도·여행 앱', '제주 로컬루트'), @('추천 기준', '리뷰 수, 광고', '로컬 기준 4가지'), @('결과물', '장소 목록', '순서와 이동시간이 정해진 하루 코스'), @('설명', '별점', 'AI가 쓴 추천 이유'), @('범위', '전국 일반', '제주 6개 권역 특화'))
$null = Tbl $s $d 48 124 864 @(180, 342, 342) 52 16 3
$null = T $s '기대 효과: 여행자는 검색 시간을 줄이고, 관광 소비는 유명 관광지 밖 동네 가게로 퍼집니다.' 48 420 864 40 15 $MUTED
Notes $s '기존 앱과 네 가지 기준으로 비교합니다. 핵심은 목록이 아니라 순서가 정해진 코스라는 점입니다.'

# ---------- 9. Restaurants table ----------
$s = New-ContentSlide '조사 결과 ①' '로컬맛집 12곳을 권역마다 2곳씩 골랐다'
$rt = @(
  @('이름', '권역', '대표 메뉴', '카카오 평점 (후기)', '구글 평점 (리뷰)'),
  @('신설오름', '제주시', '몸국, 돔베고기', '4.1 (311)', '4.2 (1,412)'),
  @('앞뱅디식당', '제주시', '각재기국, 멜국', '후기 미제공', '4.2 (866)'),
  @('오조해녀의집', '동부', '전복죽', '3.1 (76)', '3.9 (1,064)'),
  @('해녀촌 (동복)', '동부', '회국수, 물회', '3.9 (162)', '4.0 (1,499)'),
  @('춘자멸치국수', '남동부', '멸치국수', '3.7 (67)', '3.8 (257)'),
  @('공천포식당', '남동부', '물회', '4.1 (271)', '4.2 (1,555)'),
  @('삼보식당', '서귀포', '전복뚝배기, 물회', '3.0 (146)', '3.6 (1,135)'),
  @('네거리식당', '서귀포', '갈치국, 갈치조림', '3.3 (263)', '4.0 (3,599)'),
  @('부두식당 (모슬포)', '남서부', '방어회 (겨울)', '후기 미제공', '3.9 (1,257)'),
  @('덕승식당', '남서부', '생선조림', '3.6 (104)', '4.0 (739)'),
  @('한림칼국수', '서부', '보말칼국수', '3.8 (304)', '4.2 (954)'),
  @('명리동식당 본점', '서부', '흑돼지 구이', '3.9 (81)', '4.3 (790)'))
$null = Tbl $s $rt 48 108 864 @(200, 100, 214, 175, 175) 27 12
$null = T $s '출처: 카카오맵·구글 지도, 2026년 12월 14일 확인. 대표 메뉴는 일반적으로 알려진 내용이라 방문 전 확인이 필요합니다.' 48 470 820 30 11 $MUTED
Notes $s '리뷰 수는 카카오맵과 구글 지도에서 직접 확인했습니다. 부두식당과 앞뱅디식당은 카카오 후기를 받지 않는 가게입니다.'

# ---------- 10. Blog share chart ----------
$s = New-ContentSlide '조사 결과 ②' '블로그 비중이 높은 곳은 홍보 영향을 따로 살핀다'
$bd = @(@('춘자멸치국수', 0.04), @('네거리식당', 0.08), @('오조해녀의집', 0.09), @('삼보식당', 0.10), @('명리동식당', 0.10), @('덕승식당', 0.17), @('공천포식당', 0.22), @('신설오름', 0.23), @('앞뱅디식당 *', 0.28), @('한림칼국수', 0.37), @('해녀촌 (동복)', 0.57), @('부두식당 *', 0.76))
$chartOk = $false
try {
  $sh = $s.Shapes.AddChart2(-1, 57, 48, 108, 560, 390)
  $ch = $sh.Chart
  $ch.ChartData.Activate()
  $wb = $ch.ChartData.Workbook
  $ws = $wb.Worksheets.Item(1)
  $ws.Range('A1:E20').ClearContents()
  $ws.Cells.Item(1, 1).Value2 = '맛집'; $ws.Cells.Item(1, 2).Value2 = '블로그 비중'
  for ($i = 0; $i -lt $bd.Count; $i++) { $ws.Cells.Item($i + 2, 1).Value2 = $bd[$i][0]; $ws.Cells.Item($i + 2, 2).Value2 = $bd[$i][1] }
  $ch.SetSourceData("='" + $ws.Name + "'!`$A`$1:`$B`$13")
  $wb.Close()
  $ch.HasTitle = $false; $ch.HasLegend = $false
  $ch.ChartGroups(1).GapWidth = 50
  $ser = $ch.SeriesCollection(1)
  $ser.Format.Fill.Solid(); $ser.Format.Fill.ForeColor.RGB = (C $SEA)
  $ser.Points(12).Format.Fill.ForeColor.RGB = (C $ORANGE)
  $ser.Points(11).Format.Fill.ForeColor.RGB = (C $ORANGE)
  $ser.HasDataLabels = $true
  $ser.DataLabels().NumberFormat = '0%'
  $ser.DataLabels().Position = 2
  $ax = $ch.Axes(2); $ax.MinimumScale = 0; $ax.MaximumScale = 0.9; $ax.HasMajorGridlines = $false; $ax.TickLabelPosition = -4142
  $ch.Axes(1).Format.Line.ForeColor.RGB = (C $GRID)
  $f = $ch.ChartArea.Format.TextFrame2.TextRange.Font
  $f.Size = 12; $f.Name = $FONT; $f.NameFarEast = $FONT; $f.Fill.ForeColor.RGB = (C $BASALT)
  $ch.ChartArea.Format.Line.Visible = 0
  $chartOk = $true
} catch { Write-Output ("chart fallback: " + $_.Exception.Message) }
if (-not $chartOk) {
  for ($i = 0; $i -lt $bd.Count; $i++) {
    $row = $bd[$bd.Count - 1 - $i]; $y = 112 + $i * 31
    $null = T $s $row[0] 48 ($y + 4) 130 18 12 $BASALT $false 3
    $f = $SEA; if ($i -lt 2) { $f = $ORANGE }
    $null = Add-Box $s 190 $y ([math]::Max(4, 440 * $row[1])) 22 $f
    $null = T $s ("{0:P0}" -f $row[1]) (196 + 440 * $row[1]) ($y + 4) 50 18 12 $BASALT
  }
}
$null = Add-Box $s 632 108 280 390 $LIGHT 5
$null = T $s '블로그 비중' 652 126 240 22 16 $SEA $true
$null = T $s '카카오 블로그 리뷰 ÷ (카카오 후기 + 구글 리뷰)' 652 152 240 36 12 $MUTED
$null = T $s "높음`r동복 해녀촌 57% · 한림칼국수 37%`r낮음`r춘자멸치국수 4% · 네거리식당 8%" 652 200 240 100 14 $BASALT
$null = T $s '* 카카오 후기를 받지 않는 가게라 비중이 높게 나옵니다.' 652 300 240 40 12 $MUTED
$null = T $s '협찬 리뷰 수는 네이버 접근이 막혀 직접 세지 못했고, 이 비중은 참고 지표입니다.' 652 350 240 60 12 $ORANGE
Notes $s '블로그 비중은 협찬 수를 대신하는 참고 지표입니다. 실제 협찬 비중은 네이버 블로그 상위 10건을 열어 확인하는 방식으로 보완할 계획입니다.'

# ---------- 11. Attractions ----------
$s = New-ContentSlide '조사 결과 ③' '방문해 볼 만한 곳 8곳은 같은 권역 맛집과 짝을 이룬다'
$at = @(
  @('사라봉', '제주시 · 일몰', '도심 도민 산책로, 제주항 전망', '4.8 / 4.5'),
  @('다랑쉬오름', '동부 · 오전', '동부 오름 전망과 분화구', '4.8 / 4.7'),
  @('남원큰엉해안', '남동부 · 오후', '해안 절벽 산책로', '4.5 / 4.4'),
  @('따라비오름', '남동부 · 오전', '가시리 중산간 오름, 가을 억새', '4.6 / 4.6'),
  @('소천지', '서귀포 · 맑은 날 오전', '보목동 해안의 작은 용암 지형', '4.5 / 4.2'),
  @('알뜨르비행장', '남서부 · 오후', '일제강점기 비행장·격납고 유적', '4.5 / 4.4'),
  @('금오름', '서부 · 일몰', '분화구 호수가 있는 오름', '4.6 / 4.5'),
  @('신창풍차해안도로', '서부 · 일몰', '풍력발전기 해안 드라이브', '4.6 / 4.5'))
for ($i = 0; $i -lt 8; $i++) {
  $col = $i % 4; $row = [math]::Floor($i / 4)
  $x = 48 + $col * 220; $y = 112 + $row * 192; $a = $at[$i]
  $null = Add-Box $s $x $y 204 178 $LIGHT 5
  $null = RT $s ($x + 14) ($y + 14) 28 28 $SEA ("" + ($i + 1)) 12 $WHITE
  $null = T $s $a[0] ($x + 50) ($y + 17) 146 24 16 $BASALT $true
  $null = T $s $a[1] ($x + 14) ($y + 54) 180 18 12 $ORANGE $true
  $null = T $s $a[2] ($x + 14) ($y + 80) 178 50 14 $BASALT
  $null = T $s ('평점 카카오 / 구글  ' + $a[3]) ($x + 14) ($y + 148) 180 16 11 $MUTED
}
Notes $s '명소는 오름, 해안, 역사 유적을 섞었습니다. 평점은 카카오맵과 구글 지도 기준입니다.'

# ---------- 12. Day courses ----------
$s = New-ContentSlide '권역별 하루 코스' '20곳을 권역 안에서만 움직이는 하루 코스 6개로 묶었다'
$cs = @(
  @('코스 1 · 제주시', "12:00  앞뱅디식당 (각재기국)`r16:30  사라봉 (일몰)`r18:30  신설오름 (몸국)"),
  @('코스 2 · 동부', "08:30  오조해녀의집 (전복죽)`r10:00  다랑쉬오름`r12:30  해녀촌 (회국수)"),
  @('코스 3 · 남동부', "09:30  따라비오름`r12:00  춘자멸치국수`r14:30  남원큰엉해안`r17:30  공천포식당 (물회)"),
  @('코스 4 · 서귀포', "09:30  소천지`r12:00  삼보식당 (전복뚝배기)`r18:00  네거리식당 (갈치국)"),
  @('코스 5 · 남서부', "12:00  덕승식당 (생선조림)`r14:00  알뜨르비행장`r18:00  부두식당 (방어회)"),
  @('코스 6 · 서부', "09:30  금오름`r12:00  한림칼국수 (보말칼국수)`r16:30  신창풍차해안도로`r18:30  명리동식당 (흑돼지)"))
for ($i = 0; $i -lt 6; $i++) {
  $col = $i % 3; $row = [math]::Floor($i / 3)
  $x = 48 + $col * 296; $y = 110 + $row * 190
  $null = Add-Box $s $x $y 272 176 $LIGHT 5
  $null = T $s $cs[$i][0] ($x + 18) ($y + 14) 236 24 17 $SEA $true
  $tb = T $s $cs[$i][1] ($x + 18) ($y + 50) 240 116 14 $BASALT
  $tb.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 6
}
$null = T $s '장소 간 이동은 모두 렌터카 30분 이내 (거리로 잡은 예상치) · 2박 3일이면 코스 1+2, 3+4, 5+6을 하루씩' 48 488 820 18 12 $MUTED
Notes $s '코스는 동쪽에서 남쪽, 서쪽 순서로 섬을 한 바퀴 도는 구성입니다. 이동 시간은 길찾기로 다시 확인할 예정입니다.'

# ---------- 12b. Find the restaurants: signboard photo slot + Kakao Map QR ----------
$qrDir = 'C:\Users\user\AppData\Local\Temp\claude\s\359619763661\scratchpad\qr'
$finds = @(
  @('apbaengdi', '앞뱅디식당', '제주시 · 각재기국', '제주시 선덕로 32'),
  @('sinseol', '신설오름', '제주시 · 몸국', '제주시 고마로17길 2'),
  @('ojo', '오조해녀의집', '동부 · 전복죽', '서귀포시 성산읍 한도로 141-13'),
  @('haenyeochon', '해녀촌 (동복)', '동부 · 회국수', '제주시 구좌읍 동복로 33'),
  @('chunja', '춘자멸치국수', '남동부 · 멸치국수', '서귀포시 표선면 표선동서로 255'),
  @('gongcheonpo', '공천포식당', '남동부 · 물회', '서귀포시 남원읍 공천포로 89'),
  @('sambo', '삼보식당', '서귀포 · 전복뚝배기', '서귀포시 중정로 25'),
  @('negeori', '네거리식당', '서귀포 · 갈치국', '서귀포시 서문로29번길 20'),
  @('deokseung', '덕승식당', '남서부 · 생선조림', '서귀포시 대정읍 하모항구로 66'),
  @('budu', '부두식당 (모슬포)', '남서부 · 방어회', '서귀포시 대정읍 하모항구로 62'),
  @('hallim', '한림칼국수', '서부 · 보말칼국수', '제주시 한림읍 한림해안로 141'),
  @('myeongni', '명리동식당 본점', '서부 · 흑돼지', '제주시 한경면 녹차분재로 498'))
for ($pg = 0; $pg -lt 2; $pg++) {
  if ($pg -eq 0) { $s = New-ContentSlide '맛집 찾아가기 ①' '간판 사진과 QR로 코스 1~3 맛집을 바로 찾는다' } else { $s = New-ContentSlide '맛집 찾아가기 ②' '간판 사진과 QR로 코스 4~6 맛집을 바로 찾는다' }
  for ($i = 0; $i -lt 6; $i++) {
    $fd = $finds[$pg * 6 + $i]
    $col = $i % 3; $row = [math]::Floor($i / 3)
    $x = 48 + $col * 296; $y = 108 + $row * 192
    $null = Add-Box $s $x $y 272 180 $LIGHT 5
    # signboard photo slot (fill with a picture: Format Shape > Fill > Picture)
    $ph = Add-Box $s ($x + 14) ($y + 14) 156 100 $WHITE 1 'A9B8B6'
    $ph.Line.DashStyle = 4; $ph.Name = ('간판사진_' + $fd[1])
    $tf = $ph.TextFrame; $tf.WordWrap = -1; $tf.VerticalAnchor = 3
    $tr = $tf.TextRange; $tr.Text = ('간판 사진' + "`r" + '직접 찍거나 허락받은 사진'); Set-Font $tr 11 '8A9699' $false
    $tr.Paragraphs(1).Font.Size = 13; $tr.Paragraphs(1).Font.Bold = -1; $tr.ParagraphFormat.Alignment = 2
    $qr = $s.Shapes.AddPicture((Join-Path $qrDir ($fd[0] + '.png')), 0, -1, ($x + 180), ($y + 14), 80, 80)
    $qr.Name = ('카카오맵QR_' + $fd[1])
    $null = T $s '카카오맵' ($x + 180) ($y + 98) 80 14 10 $MUTED $false 2
    $null = T $s $fd[1] ($x + 14) ($y + 124) 246 22 16 $BASALT $true
    $null = T $s $fd[2] ($x + 14) ($y + 148) 246 14 11 $ORANGE $true
    $null = T $s $fd[3] ($x + 14) ($y + 164) 246 14 10 $MUTED
  }
  $null = T $s 'QR은 카카오맵 장소 페이지로 연결됩니다 · 간판 사진 자리는 도형 서식 > 채우기 > 그림으로 바꿀 수 있습니다' 48 494 820 14 10 $MUTED
  Notes $s '휴대폰 카메라로 QR을 찍으면 카카오맵 장소 페이지가 열립니다. 간판 사진은 저작권 때문에 비워 두었고, 직접 찍거나 가게 허락을 받은 사진으로 채웁니다.'
}

# ---------- 13. Seasonal calendar ----------
$s = New-ContentSlide '달별 제철음식' '12월 지금은 방어·옥돔·감귤·한라봉이 제철이다'
$foods = @(@('고사리', 4, 5, 'land'), @('멜(멸치)', 4, 6, 'sea'), @('성게', 5, 7, 'sea'), @('자리돔', 5, 8, 'sea'), @('한치', 6, 8, 'sea'), @('갈치', 7, 10, 'sea'), @('고등어', 9, 11, 'sea'), @('옥돔', 10, 3, 'sea'), @('방어', 11, 2, 'sea'), @('노지 감귤', 11, 1, 'land'), @('한라봉', 12, 3, 'land'))
$x0 = 190; $mw = 58; $y0 = 150; $stp = 27
$bottom = $y0 + $stp * ($foods.Count - 1) + 16
$null = Add-Box $s ($x0 + 11 * $mw) 112 $mw ($bottom - 112) $TINT
$null = T $s '지금' ($x0 + 11 * $mw) 96 $mw 14 11 $SEA $true 2
for ($m = 1; $m -le 12; $m++) {
  $null = L $s ($x0 + ($m - 1) * $mw) 112 ($x0 + ($m - 1) * $mw) $bottom $GRID 0.75
  $mc = $MUTED; $mb = $false; if ($m -eq 12) { $mc = $BASALT; $mb = $true }
  $null = T $s ("" + $m + "월") ($x0 + ($m - 1) * $mw) 118 $mw 16 11 $mc $mb 2
}
$null = L $s ($x0 + 12 * $mw) 112 ($x0 + 12 * $mw) $bottom $GRID 0.75
for ($i = 0; $i -lt $foods.Count; $i++) {
  $fd = $foods[$i]; $y = $y0 + $i * $stp
  $null = T $s $fd[0] 48 ($y - 8) 130 18 13 $BASALT ($fd[0] -eq '방어')
  $col = $SEA; if ($fd[3] -eq 'land') { $col = $ORANGE }
  if ($fd[1] -le $fd[2]) { $segs = @(, @($fd[1], $fd[2])) } else { $segs = @(@($fd[1], 12), @(1, $fd[2])) }
  foreach ($sg in $segs) {
    $null = Add-Box $s ($x0 + ($sg[0] - 1) * $mw + 3) ($y - 7) (($sg[1] - $sg[0] + 1) * $mw - 6) 14 $col 5
  }
}
$null = Add-Box $s $x0 470 26 12 $SEA 5
$null = T $s '해산물' ($x0 + 34) 468 80 16 12 $BASALT
$null = Add-Box $s ($x0 + 110) 470 26 12 $ORANGE 5
$null = T $s '농산물' ($x0 + 144) 468 80 16 12 $BASALT
$null = T $s '대략적인 시기이며 해마다 다를 수 있음' 560 468 340 16 11 $MUTED $false 3
Notes $s '웹앱은 여행 날짜의 달을 이 달력에 대입해, 제철이 맞는 식당을 코스에 먼저 넣습니다. 예: 12월이면 모슬포 부두식당의 방어회.'

# ---------- 13b. Monthly seasonal food photos ----------
$photoDir = 'C:\Users\user\AppData\Local\Temp\claude\s\359619763661\scratchpad\photos'
$s = New-ContentSlide '달별 제철음식 사진' '달마다 하나, 그달에 먹으러 갈 제주 제철음식'
$mon = @(
  @('gamgyul', '노지 감귤', '방어·옥돔·한라봉', 0.5, 0, 0.5), @('bangeo', '방어', '옥돔·한라봉', 0.5, 0, 0.5), @('hallabong', '한라봉', '옥돔', 0.5, 0, 0.5),
  @('gosari', '고사리', '멜', 0.5, 0, 0.5), @('mel', '멜 (멸치)', '성게·자리돔', 0.5, 0.3, 0.2), @('seongge', '성게', '멜·자리돔·한치', 0.5, 0, 0.5),
  @('jari', '자리돔', '성게·한치·갈치', 0.5, 0, 0.5), @('hanchi', '한치', '자리돔·갈치', 0.5, 0, 0.5), @('galchi', '갈치', '고등어', 0.3, 0, 0.5),
  @('godeungeo', '고등어', '갈치·옥돔', 0.5, 0, 0.5), @('okdom', '옥돔', '고등어·방어·감귤', 0.5, 0, 0.5), @('bangeo', '방어', '옥돔·감귤·한라봉', 0.5, 0, 0.5))
$cw = 134; $gap = 12; $phH = 92
for ($m = 0; $m -lt 12; $m++) {
  $col = $m % 6; $row = [math]::Floor($m / 6)
  $x = 48 + $col * ($cw + $gap); $y = 106 + $row * 196
  $now = ($m -eq 11)
  if ($now) { $bg = $TINT } else { $bg = $LIGHT }
  $null = Add-Box $s $x $y $cw 184 $bg 5
  $file = Join-Path $photoDir ($mon[$m][0] + '.jpg')
  if (Test-Path $file) {
    $pic = $s.Shapes.AddPicture($file, 0, -1, $x, $y, -1, -1)
    $pic.LockAspectRatio = 0; $pic.ScaleHeight(1, -1); $pic.ScaleWidth(1, -1)
    $pw = $pic.Width; $picH = $pic.Height; $r = $cw / $phH; $pre = $picH * $mon[$m][4]; $eh = $picH - $pre
    if ($pw / $eh -gt $r) { $cut = $pw - $eh * $r; $pic.PictureFormat.CropLeft = $cut * $mon[$m][5]; $pic.PictureFormat.CropRight = $cut * (1 - $mon[$m][5]); $pic.PictureFormat.CropTop = $pre }
    else { $cut = $eh - $pw / $r; $pic.PictureFormat.CropTop = $pre + $cut * $mon[$m][3]; $pic.PictureFormat.CropBottom = $cut * (1 - $mon[$m][3]) }
    $pic.LockAspectRatio = -1; $pic.Width = [single]$cw; $pic.Left = [single]$x; $pic.Top = [single]$y
    $pic.Name = ('제철사진_' + ($m + 1) + '월')
  } else {
    $null = RT $s $x $y $cw $phH 'C9D6D4' '사진 준비 중' 11 $MUTED 1 $false
  }
  $mc = $SEA; if ($now) { $mc = $ORANGE }
  $lbl = ("" + ($m + 1) + '월'); if ($now) { $lbl += ' · 지금' }
  $null = T $s $lbl ($x + 10) ($y + $phH + 8) ($cw - 20) 16 12 $mc $true
  $null = T $s $mon[$m][1] ($x + 10) ($y + $phH + 28) ($cw - 20) 22 16 $BASALT $true
  $null = T $s ('함께: ' + $mon[$m][2]) ($x + 10) ($y + $phH + 56) ($cw - 20) 30 10 $MUTED
}
$null = T $s '사진: 위키미디어 공용 (CC 라이선스, 일부 잘라서 사용) · 저작자와 라이선스는 마지막 장 「사진 출처」 참고' 48 500 820 14 10 $MUTED
Notes $s '달마다 대표 제철음식 하나를 골랐습니다. 2월과 12월은 모두 방어 철이라 겹칩니다. 시기는 대략적인 기준이라 해마다 다를 수 있습니다.'

# ---------- 14. Tech ----------
$s = New-ContentSlide '기술 구성과 데이터' '웹앱은 5개 층으로, 장소 데이터는 직접 검증해 쌓는다'
$tech = @(@('화면', 'HTML/CSS/JS 또는 React', '취향 입력, 코스 결과 화면'), @('AI', 'Claude API', '장소 선택, 순서 배치, 추천 이유 작성'), @('지도·이동시간', '카카오·네이버 지도 API', '동선 표시, 이동시간 계산'), @('데이터', '스프레드시트 → JSON', '장소 정보 관리'), @('배포', 'GitHub Pages, Vercel', '발표 당일 접속 주소'))
for ($i = 0; $i -lt 5; $i++) {
  $x = 48 + $i * 176
  $null = Add-Box $s $x 112 160 176 $LIGHT 5
  $null = T $s $tech[$i][0] ($x + 14) 128 132 22 16 $SEA $true
  $null = T $s $tech[$i][1] ($x + 14) 158 132 44 14 $BASALT $true
  $null = T $s $tech[$i][2] ($x + 14) 214 132 60 13 $MUTED
}
$null = Add-Box $s 48 308 420 180 $TINT 5
$null = T $s '장소 데이터 항목' 66 324 384 22 15 $SEA $true
$null = T $s '이름, 권역, 종류, 대표 메뉴, 영업시간·브레이크타임·휴무일, 좌표, 충족한 로컬 기준, 혼밥 가능 여부, 제철 시기, 한 줄 소개' 66 354 384 120 14 $BASALT
$null = Add-Box $s 492 308 420 180 $TINT 5
$null = T $s '수집 방법' 510 324 384 22 15 $SEA $true
$null = T $s "공공데이터: 비짓제주, 제주도 모범·향토음식점 목록`r도민 추천: 동기·지인 설문, 지역 커뮤니티`r직접 확인: 영업시간·휴무일은 지도 앱으로 재검증`r목표: 권역당 식당 10 + 명소 8, 총 약 100곳" 510 354 384 124 13 $BASALT
Notes $s 'AI가 장소를 지어내지 않도록, 직접 검증한 장소 목록만 AI에게 줍니다.'

# ---------- 15. Plan ----------
$s = New-ContentSlide '개발 단계' '한 권역으로 먼저 완성하고 제주 전역으로 넓힌다'
$ph = @(@('기획', '주제·타깃·로컬 기준 확정, 기획서'), @('데이터', '권역별 장소 조사, 시트 정리'), @('화면 설계', '입력·결과 화면 시안'), @('프로토타입', '동부 권역 1곳으로 AI 코스 생성'), @('확장', '나머지 5개 권역 추가, 지도 연동'), @('마무리', '테스트, 배포, 발표 준비'))
$null = L $s 112 200 848 200 $GRID 2
for ($i = 0; $i -lt 6; $i++) {
  $cx = 112 + $i * 147.2
  $f = $SEA; if ($i -eq 0) { $f = $ORANGE }
  $null = RT $s ($cx - 22) 178 44 44 $f ("" + ($i + 1)) 17 $WHITE
  $null = T $s $ph[$i][0] ($cx - 66) 236 132 24 17 $BASALT $true 2
  $null = T $s $ph[$i][1] ($cx - 64) 266 128 70 13 $MUTED $false 2
}
$null = T $s '지금 여기' 46 150 132 18 12 $ORANGE $true 2
$null = RT $s 48 384 864 60 $LIGHT '부트캠프 전체 기간과 발표일이 정해지면 단계별 날짜를 붙입니다' 15 $BASALT 5 $false
Notes $s '데이터를 먼저 채우고, 동부 권역 하나로 동작을 확인한 뒤 전역으로 넓힙니다.'

# ---------- 16. Risks ----------
$s = New-ContentSlide '리스크와 대응' '가장 큰 리스크는 데이터 양, 한 권역부터 완성해 대응한다'
$rk = @(@('리스크', '대응'), @('100곳 조사가 기간 안에 끝나지 않음', '권역당 최소 8곳으로 줄이고, 동부 권역부터 완성'), @('AI가 없는 가게나 틀린 정보를 만듦', 'DB에 있는 장소만 고르도록 프롬프트에서 제한'), @('영업시간·폐업 정보가 바뀜', '데이터에 확인일을 넣고, 화면에 "방문 전 확인" 안내'), @('로컬 기준이 주관적이라는 지적', '4가지 기준과 출처를 장소마다 표시'), @('지도 API 사용량·비용', '무료 한도 안에서, 이동시간은 미리 계산해 저장'))
$null = Tbl $s $rk 48 118 864 @(330, 534) 54 15
Notes $s '리스크 다섯 가지와 대응입니다. 범위를 한 권역으로 좁혀 완성도를 먼저 확보합니다.'

# ---------- 17. Closing ----------
$s = $pres.Slides.Add($pres.Slides.Count + 1, 12); $script:n++
$null = Add-Box $s 0 0 960 540 $BASALT
$null = T $s '기대 효과' 64 70 400 20 14 $ORANGE $true
$null = T $s '도민의 하루를 여행자의 하루로' 64 96 832 56 36 $WHITE $true
$ef = @(@('여행자', '검색 시간을 줄이고, 웨이팅 없이 제주다운 경험을 한다'), @('지역', '관광 소비가 유명 관광지 밖 동네 가게로 퍼진다'), @('부트캠프', '로컬 데이터 + AI 생성이라는 과정 취지에 맞는 결과물을 시연한다'))
for ($i = 0; $i -lt 3; $i++) {
  $x = 64 + $i * 284
  $null = Add-Box $s $x 190 264 160 '2A3A3F' 5
  $null = T $s $ef[$i][0] ($x + 20) 210 224 24 18 $ORANGE $true
  $null = T $s $ef[$i][1] ($x + 20) 244 224 90 15 'DDE6E4'
}
$null = T $s '다음 단계' 64 392 400 20 14 $ORANGE $true
$null = T $s '권역별 장소 조사  →  화면 시안  →  동부 권역 프로토타입' 64 418 832 30 20 $WHITE $true
Notes $s '세 가지 기대 효과와 다음 단계로 마무리합니다.'

# ---------- 18. Photo credits (appendix) ----------
$s = New-ContentSlide '부록' '사진 출처'
$credits = Import-Clixml (Join-Path $photoDir 'meta.xml')
$names = @{ gamgyul = '노지 감귤'; bangeo = '방어'; hallabong = '한라봉'; gosari = '고사리'; mel = '멜'; seongge = '성게'; jari = '자리돔'; hanchi = '한치'; galchi = '갈치'; godeungeo = '고등어'; okdom = '옥돔' }
$rowsC = @(, @('음식', '파일 (commons.wikimedia.org)', '저작자', '라이선스'))
foreach ($c in ($credits | Where-Object { (Test-Path $_.file) -and (Get-Item $_.file).Length -gt 0 })) { $rowsC += , @($names[$c.key], ($c.title -replace '^File:', ''), $c.artist, $c.lic) }
$null = Tbl $s $rowsC 48 104 864 @(90, 430, 214, 130) 30 10
$null = T $s '모든 사진은 슬라이드에 맞게 잘라서 사용했습니다. 파일 이름으로 위키미디어 공용에서 원본과 라이선스 전문을 볼 수 있습니다.' 48 488 820 14 10 $MUTED
Notes $s '제철음식 사진은 위키미디어 공용의 자유 이용 사진입니다. CC BY·CC BY-SA 라이선스는 저작자 표시가 조건이라 이 장을 지우지 않습니다.'

$pres.SaveAs($outPath)
for ($i = 1; $i -le $pres.Slides.Count; $i++) { $pres.Slides.Item($i).Export(("{0}\slide-{1:D2}.png" -f $pngDir, $i), 'PNG', 1280, 720) }
Write-Output ("saved " + $pres.Slides.Count + " slides, chartOk=" + $chartOk)
$pres.Close()
$pp.Quit()
