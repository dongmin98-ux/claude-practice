$ErrorActionPreference = "Stop"
$out = "C:\Users\user\Desktop\claude-실습\국내_리테일_투자자_동향_임원보고_20260812.pptx"

function C([int]$r,[int]$g,[int]$b) { return $r + $g*256 + $b*65536 }
$NAVY  = C 31 58 95
$NAVY2 = C 15 41 71
$SLATE = C 92 100 112
$RED   = C 179 38 30
$GREEN = C 20 107 60
$LGRAY = C 246 248 251
$BORD  = C 195 204 216
$WHITE = C 255 255 255
$INK   = C 26 26 26
$REDBG = C 251 233 231
$GRNBG = C 228 242 232
$AMBBG = C 253 246 232

$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Add($false)
$pres.PageSetup.SlideWidth  = 960
$pres.PageSetup.SlideHeight = 540
$slide = $pres.Slides.Add(1, 12)   # ppLayoutBlank

function Box([single]$l,[single]$t,[single]$w,[single]$h,$fill,$lineColor,[single]$lineW) {
  $s = $slide.Shapes.AddShape(1, $l, $t, $w, $h)
  if ($fill -eq $null) { $s.Fill.Visible = 0 } else { $s.Fill.Visible = -1; $s.Fill.ForeColor.RGB = $fill; $s.Fill.Solid() }
  if ($lineColor -eq $null) { $s.Line.Visible = 0 } else { $s.Line.Visible = -1; $s.Line.ForeColor.RGB = $lineColor; $s.Line.Weight = $lineW }
  $s.Shadow.Visible = 0
  $s.TextFrame.TextRange.Text = ""
  return $s
}

function Txt([single]$l,[single]$t,[single]$w,[single]$h,[string]$text,[single]$size,[bool]$bold,[int]$color,[int]$align,[single]$space) {
  $s = $slide.Shapes.AddTextbox(1, $l, $t, $w, $h)
  $tf = $s.TextFrame
  $tf.WordWrap = -1
  $tf.AutoSize = 0
  $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
  $tr = $tf.TextRange
  $tr.Text = $text
  $tr.Font.Name = "맑은 고딕"
  $tr.Font.NameFarEast = "맑은 고딕"
  $tr.Font.Size = $size
  $tr.Font.Bold = $(if ($bold) { -1 } else { 0 })
  $tr.Font.Color.RGB = $color
  $tr.ParagraphFormat.Alignment = $align
  $tr.ParagraphFormat.SpaceWithin = $space
  return $s
}

# ---------- 헤더 ----------
Box 0 0 960 56 $NAVY $null 0 | Out-Null
Txt 26 12 620 30 "국내 리테일 투자자 동향" 21 $true $WHITE 1 0.9 | Out-Null
Txt 560 17 376 24 "임원 보고  |  2026. 8. 12.  |  데이터 기준 8. 11. 종가" 10.5 $false (C 190 205 225) 3 0.9 | Out-Null
Box 0 56 960 3 (C 200 165 90) $null 0 | Out-Null

# ---------- 헤드라인 ----------
Box 26 72 908 46 $LGRAY $BORD 0.75 | Out-Null
Box 26 72 5 46 $NAVY $null 0 | Out-Null
Txt 42 82 880 30 "개인은 사상 최대 규모로 매수했으나 레버리지 여력은 소진 국면 — 8월 들어 외국인·기관으로 매수 주체 이동 중" 14 $true $NAVY2 1 0.95 | Out-Null

# ---------- KPI 3종 ----------
$kpi = @(
  @{ l=26;  label="개인 누적 순매수";  val="214조원";   sub="연초~8.7 · 전년 동기의 15배 이상"; col=$NAVY2 },
  @{ l=336; label="신용융자 잔고";      val="30조 미만"; sub="6.24 38.6조 → 6개월 만의 최저";    col=$RED   },
  @{ l=646; label="코스피 (8.7 종가)";  val="-33%";     sub="6월 고점 대비 · 7월 한 달 -22.1%"; col=$RED   }
)
foreach ($k in $kpi) {
  Box $k.l 130 288 92 $WHITE $BORD 0.75 | Out-Null
  Box $k.l 130 288 3 $NAVY $null 0 | Out-Null
  Txt ($k.l+14) 142 260 16 $k.label 10 $true $SLATE 1 0.9 | Out-Null
  Txt ($k.l+14) 160 260 30 $k.val 25 $true $k.col 1 0.9 | Out-Null
  Txt ($k.l+14) 196 260 18 $k.sub 8.8 $false $SLATE 1 0.9 | Out-Null
}

# ---------- 좌: 리스크 / 우: 반등 논거 ----------
Box 26 236 444 26 $REDBG (C 226 168 160) 0.75 | Out-Null
Txt 38 242 420 16 "리스크 요인" 11.5 $true (C 140 29 24) 1 0.9 | Out-Null
Box 26 262 444 122 $WHITE $BORD 0.75 | Out-Null
$riskTxt = "외국인 상반기 코스피 148.3조원 순매도 — 사상 최대, 이 중 92%가 삼성전자·SK하이닉스에 집중" + [char]13 +
           "고객예탁금 140조 → 104조, 반대매매 반복으로 개인의 추가 매수 여력 제한" + [char]13 +
           "레버리지·미국주식 손실 추정 합계 100조원대 — 단, 산출 근거 미공개 [추정]" + [char]13 +
           "KB: 미국 빅테크 AI 투자 둔화, 중국 D램 점유율 5분기 만에 3배 [해석]"
$r = Txt 40 272 418 104 $riskTxt 10.2 $false $INK 1 1.15
$r.TextFrame.TextRange.ParagraphFormat.Bullet.Visible = -1
$r.TextFrame.TextRange.ParagraphFormat.Bullet.Type = 1
$r.TextFrame.TextRange.ParagraphFormat.Bullet.Character = 8226
$r.TextFrame.TextRange.ParagraphFormat.Bullet.RelativeSize = 0.9
$r.TextFrame.TextRange.IndentLevel = 1
$r.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 5

Box 490 236 444 26 $GRNBG (C 160 200 172) 0.75 | Out-Null
Txt 502 242 420 16 "반등 논거 (반대 근거)" 11.5 $true (C 20 83 45) 1 0.9 | Out-Null
Box 490 262 444 122 $WHITE $BORD 0.75 | Out-Null
$bullTxt = "8.1~10 반도체 수출 99.5억 달러 (+155.4%), 총수출 +45.3%" + [char]13 +
           "외국인 4거래일 연속 매도 후 순매수 전환, 기관 3거래일 연속 순매수" + [char]13 +
           "삼성전자+SK하이닉스 시총 비중 58.9%(6.25) → 46.3%(8.6), 쏠림 완화" + [char]13 +
           "모건스탠리 비중확대 상향(8.2), 목표 9,000 — ""레버리지 과열에 따른 기술적 조정"" [해석]"
$b = Txt 504 272 418 104 $bullTxt 10.2 $false $INK 1 1.15
$b.TextFrame.TextRange.ParagraphFormat.Bullet.Visible = -1
$b.TextFrame.TextRange.ParagraphFormat.Bullet.Type = 1
$b.TextFrame.TextRange.ParagraphFormat.Bullet.Character = 8226
$b.TextFrame.TextRange.ParagraphFormat.Bullet.RelativeSize = 0.9
$b.TextFrame.TextRange.IndentLevel = 1
$b.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 5

# ---------- 시사점 ----------
Box 26 396 908 62 $AMBBG (C 230 201 138) 0.75 | Out-Null
Box 26 396 5 62 (C 200 165 90) $null 0 | Out-Null
Txt 42 404 130 16 "시사점 [해석]" 10.5 $true (C 124 74 3) 1 0.9 | Out-Null
$imp = "지수 방향성보다 매수 주체 전환 여부가 관건. 개인 매수력 회복(예탁금·신용융자 반등)과 외국인 순매수 지속이 확인되기 전까지 반등의 지속성 판단은 유보가 타당. 씨티도 한국 펀더멘털을 12개국 중 1위로 평가하면서도 같은 이유로 Neutral을 유지 중."
Txt 42 422 880 32 $imp 10.5 $false (C 60 45 20) 1 1.1 | Out-Null

# ---------- 푸터 ----------
Box 26 466 908 0.8 $BORD $null 0 | Out-Null
$foot = "수치 신뢰도 — 개인 순매수 214조는 ETF·넥스트레이드 합산 기준(코스피 현물 기준 상반기는 99.2조)으로 기준 혼용 시 과대계상 주의. 손실 추정치는 출처가 추정임을 명시. 코스피 고점 시점은 출처 간 6.19/6.22/6.25로 상이." + [char]13 +
        "출처 — 서울경제(8.9·8.10·8.11), 한국경제(7.1), 뉴시스(8.4), 아주경제(8.3), KB의 생각, BigGo Finance(8.11), Bitget News(7.26), 서울신문(8.4)  |  2차 언론보도 기반이며 KRX·금융투자협회 원자료 미대조"
Txt 26 474 908 40 $foot 8 $false $SLATE 1 1.2 | Out-Null

$pres.SaveAs($out)
$pres.Close()
$ppt.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
"SAVED: $out"
