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

