# Build Gravitatsiya maydoni .pptx
$ErrorActionPreference = 'Stop'

$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Add($false)

# 16:9 slayd o'lchami (EMU emas, points)
$pres.PageSetup.SlideWidth  = 960
$pres.PageSetup.SlideHeight = 540

# Layout konstantalari
$ppLayoutBlank = 12
$msoShapeOval = 9
$msoShapeRectangle = 1

# Ranglar (BGR formatida — PowerPoint uchun)
function RGB($r,$g,$b) { return [int]($b * 65536 + $g * 256 + $r) }
$colorBg      = RGB 26 26 46       # to'q ko'k fon
$colorAccent  = RGB 249 178 72     # to'q sariq
$colorPurple  = RGB 83 52 131
$colorWhite   = RGB 255 255 255
$colorBlue    = RGB 30 96 145
$colorRed     = RGB 215 38 61
$colorBox     = RGB 22 33 62
$colorGray    = RGB 170 170 170

function Add-Slide {
    param([string]$Title, [string]$Body, [bool]$IsTitle = $false)
    $slide = $pres.Slides.Add($pres.Slides.Count + 1, $ppLayoutBlank)

    # Fon
    $slide.FollowMasterBackground = $false
    $slide.Background.Fill.ForeColor.RGB = $colorBg
    $slide.Background.Fill.Solid()

    if ($IsTitle) {
        $tb = $slide.Shapes.AddTextbox(1, 60, 180, 840, 120)
        $tf = $tb.TextFrame.TextRange
        $tf.Text = $Title
        $tf.Font.Size = 60
        $tf.Font.Bold = $true
        $tf.Font.Color.RGB = $colorAccent
        $tf.ParagraphFormat.Alignment = 2

        if ($Body) {
            $sb = $slide.Shapes.AddTextbox(1, 60, 320, 840, 80)
            $sf = $sb.TextFrame.TextRange
            $sf.Text = $Body
            $sf.Font.Size = 28
            $sf.Font.Color.RGB = $colorGray
            $sf.ParagraphFormat.Alignment = 2
        }
    } else {
        # Sarlavha
        $tb = $slide.Shapes.AddTextbox(1, 50, 30, 860, 60)
        $tf = $tb.TextFrame.TextRange
        $tf.Text = $Title
        $tf.Font.Size = 36
        $tf.Font.Bold = $true
        $tf.Font.Color.RGB = $colorAccent

        # Chiziq
        $line = $slide.Shapes.AddLine(50, 95, 910, 95)
        $line.Line.ForeColor.RGB = $colorPurple
        $line.Line.Weight = 2

        if ($Body) {
            $bb = $slide.Shapes.AddTextbox(1, 60, 110, 840, 400)
            $bf = $bb.TextFrame.TextRange
            $bf.Text = $Body
            $bf.Font.Size = 22
            $bf.Font.Color.RGB = $colorWhite
        }
    }
    return $slide
}

function Add-Formula {
    param($Slide, [string]$Text, [int]$Top = 250)
    $box = $Slide.Shapes.AddShape($msoShapeRectangle, 130, $Top, 700, 70)
    $box.Fill.ForeColor.RGB = $colorBox
    $box.Line.ForeColor.RGB = $colorAccent
    $box.Line.Weight = 3
    $tf = $box.TextFrame.TextRange
    $tf.Text = $Text
    $tf.Font.Size = 28
    $tf.Font.Bold = $true
    $tf.Font.Color.RGB = $colorWhite
    $tf.ParagraphFormat.Alignment = 2
    return $box
}

# ============ SLAYDLAR ============

# 1. Sarlavha
$s1 = Add-Slide -Title "GRAVITATSIYA MAYDONI" -Body "Fizika - Mexanika bo'limi" -IsTitle $true
# Yer
$earth = $s1.Shapes.AddShape($msoShapeOval, 380, 360, 120, 120)
$earth.Fill.ForeColor.RGB = $colorBlue
$earth.Line.ForeColor.RGB = $colorWhite
$earth.TextFrame.TextRange.Text = "Yer"
$earth.TextFrame.TextRange.Font.Color.RGB = $colorWhite
$earth.TextFrame.TextRange.Font.Size = 18
$earth.TextFrame.TextRange.Font.Bold = $true
# Oy
$moon = $s1.Shapes.AddShape($msoShapeOval, 580, 400, 40, 40)
$moon.Fill.ForeColor.RGB = (RGB 200 200 200)
$moon.Line.ForeColor.RGB = $colorWhite
# Orbita chiziq
$orbit = $s1.Shapes.AddShape($msoShapeOval, 360, 410, 280, 50)
$orbit.Fill.Visible = 0
$orbit.Line.ForeColor.RGB = $colorAccent
$orbit.Line.DashStyle = 4

# 2. Reja
$body2 = "1. Gravitatsiya tushunchasi`r2. Butun olam tortishish qonuni`r3. Gravitatsiya maydoni va xususiyatlari`r4. Maydon kuchlanganligi`r5. Erkin tushish tezlanishi`r6. Gravitatsion potensial`r7. Kosmik tezliklar`r8. Amaliy ahamiyati"
Add-Slide -Title "Reja" -Body $body2 | Out-Null

# 3. Tushuncha
$body3 = "Gravitatsiya - barcha massaga ega bo'lgan jismlarning bir-birini tortish hodisasidir.`r`rTabiatdagi 4 ta fundamental kuchlanish:`r  - Gravitatsion`r  - Elektromagnit`r  - Kuchli yadroviy`r  - Kuchsiz yadroviy`r`rIsaak Nyuton 1687-yilda matematik tarzda ifodalagan."
Add-Slide -Title "1. Gravitatsiya tushunchasi" -Body $body3 | Out-Null

# 4. Nyuton qonuni
$s4 = Add-Slide -Title "2. Butun olam tortishish qonuni" -Body "Ikki nuqtaviy jism bir-birini massalari ko'paytmasiga to'g'ri, masofa kvadratiga teskari proportsional kuch bilan tortadi:"
Add-Formula -Slide $s4 -Text "F = G * (m1 * m2) / r^2" -Top 240 | Out-Null
$exp = $s4.Shapes.AddTextbox(1, 60, 330, 840, 180)
$exp.TextFrame.TextRange.Text = "F  - tortishish kuchi (N)`rm1, m2  - jismlar massasi (kg)`rr  - oradagi masofa (m)`rG = 6,674 * 10^-11 N*m^2/kg^2  - gravitatsion doimiy"
$exp.TextFrame.TextRange.Font.Size = 22
$exp.TextFrame.TextRange.Font.Color.RGB = $colorWhite

# 5. Ikki jism diagrammasi
$s5 = Add-Slide -Title "Ikki jism o'rtasidagi tortishish"
$b1 = $s5.Shapes.AddShape($msoShapeOval, 150, 230, 100, 100)
$b1.Fill.ForeColor.RGB = $colorBlue
$b1.TextFrame.TextRange.Text = "m1"
$b1.TextFrame.TextRange.Font.Size = 24
$b1.TextFrame.TextRange.Font.Bold = $true
$b1.TextFrame.TextRange.Font.Color.RGB = $colorWhite

$b2 = $s5.Shapes.AddShape($msoShapeOval, 700, 250, 70, 70)
$b2.Fill.ForeColor.RGB = $colorAccent
$b2.TextFrame.TextRange.Text = "m2"
$b2.TextFrame.TextRange.Font.Size = 22
$b2.TextFrame.TextRange.Font.Bold = $true

# masofa chizig'i
$dist = $s5.Shapes.AddLine(255, 280, 700, 280)
$dist.Line.ForeColor.RGB = $colorWhite
$dist.Line.DashStyle = 4

$rLabel = $s5.Shapes.AddTextbox(1, 450, 245, 60, 30)
$rLabel.TextFrame.TextRange.Text = "r"
$rLabel.TextFrame.TextRange.Font.Size = 22
$rLabel.TextFrame.TextRange.Font.Bold = $true
$rLabel.TextFrame.TextRange.Font.Color.RGB = $colorWhite

# Kuch strelkalari
$arr1 = $s5.Shapes.AddLine(280, 280, 380, 280)
$arr1.Line.ForeColor.RGB = $colorRed
$arr1.Line.Weight = 4
$arr1.Line.EndArrowheadStyle = 2

$arr2 = $s5.Shapes.AddLine(680, 280, 580, 280)
$arr2.Line.ForeColor.RGB = $colorRed
$arr2.Line.Weight = 4
$arr2.Line.EndArrowheadStyle = 2

$flbl1 = $s5.Shapes.AddTextbox(1, 320, 245, 40, 30)
$flbl1.TextFrame.TextRange.Text = "F"
$flbl1.TextFrame.TextRange.Font.Size = 22
$flbl1.TextFrame.TextRange.Font.Bold = $true
$flbl1.TextFrame.TextRange.Font.Color.RGB = $colorRed

$flbl2 = $s5.Shapes.AddTextbox(1, 610, 245, 40, 30)
$flbl2.TextFrame.TextRange.Text = "F"
$flbl2.TextFrame.TextRange.Font.Size = 22
$flbl2.TextFrame.TextRange.Font.Bold = $true
$flbl2.TextFrame.TextRange.Font.Color.RGB = $colorRed

$note = $s5.Shapes.AddTextbox(1, 60, 430, 840, 60)
$note.TextFrame.TextRange.Text = "Kuchlar Nyutonning III qonuniga muvofiq teng va qarama-qarshi yo'nalgan."
$note.TextFrame.TextRange.Font.Size = 20
$note.TextFrame.TextRange.Font.Color.RGB = $colorWhite
$note.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# 6. Gravitatsiya maydoni
$body6 = "Gravitatsiya maydoni - massaga ega bo'lgan jism atrofidagi fazoning shunday holatiki, unga kiritilgan boshqa massali jismga tortish kuchi ta'sir qiladi.`r`rXususiyatlari:`r  - Materiyaning maxsus shakli`r  - Markaziy va potensial maydon`r  - Cheksiz radiusda ta'sir qiladi`r  - Ekran bilan to'sib bo'lmaydi`r  - Manbasi - har qanday massali jism"
Add-Slide -Title "3. Gravitatsiya maydoni" -Body $body6 | Out-Null

# 7. Maydon chiziqlari
$s7 = Add-Slide -Title "Gravitatsiya maydon chiziqlari"
$cm = $s7.Shapes.AddShape($msoShapeOval, 430, 230, 100, 100)
$cm.Fill.ForeColor.RGB = $colorBlue
$cm.TextFrame.TextRange.Text = "M"
$cm.TextFrame.TextRange.Font.Size = 24
$cm.TextFrame.TextRange.Font.Bold = $true
$cm.TextFrame.TextRange.Font.Color.RGB = $colorWhite

# 8 ta strelka markazga qaragan
$cx = 480; $cy = 280
$arrows = @(
    @(800, 280), @(160, 280), @(480, 110), @(480, 450),
    @(710, 130), @(250, 130), @(710, 430), @(250, 430)
)
foreach ($pt in $arrows) {
    $sx = $pt[0]; $sy = $pt[1]
    # Markazgacha 60 px qoldirish
    $dx = $cx - $sx; $dy = $cy - $sy
    $len = [Math]::Sqrt($dx*$dx + $dy*$dy)
    $ex = $sx + $dx * (($len - 60) / $len)
    $ey = $sy + $dy * (($len - 60) / $len)
    $line = $s7.Shapes.AddLine($sx, $sy, $ex, $ey)
    $line.Line.ForeColor.RGB = $colorRed
    $line.Line.Weight = 2.5
    $line.Line.EndArrowheadStyle = 2
}

# 8. Maydon kuchlanganligi
$s8 = Add-Slide -Title "4. Maydon kuchlanganligi" -Body "Berilgan nuqtadagi kuchlanganlik - shu nuqtaga qo'yilgan birlik massali jismga ta'sir qiluvchi kuch:"
Add-Formula -Slide $s8 -Text "g = F / m = G * M / r^2" -Top 220 | Out-Null
$e8 = $s8.Shapes.AddTextbox(1, 60, 320, 840, 180)
$e8.TextFrame.TextRange.Text = "g  - maydon kuchlanganligi (N/kg yoki m/s^2)`rM  - maydon manbai jism massasi (kg)`rr  - manbagacha bo'lgan masofa (m)`r`rKuchlanganlik - vektor kattalik. U doimo maydon manbaiga yo'nalgan."
$e8.TextFrame.TextRange.Font.Size = 22
$e8.TextFrame.TextRange.Font.Color.RGB = $colorWhite

# 9. Erkin tushish tezlanishi
$s9 = Add-Slide -Title "5. Erkin tushish tezlanishi" -Body "Yer sirtidagi gravitatsiya maydoni kuchlanganligi:"
Add-Formula -Slide $s9 -Text "g = G * M_Yer / R_Yer^2 ≈ 9,81 m/s^2" -Top 200 | Out-Null
$e9 = $s9.Shapes.AddTextbox(1, 60, 300, 840, 200)
$e9.TextFrame.TextRange.Text = "Yer haqidagi ma'lumotlar:`r  - Massa: M = 5,97 * 10^24 kg`r  - Radius: R = 6 371 km`r  - g (sirtda) = 9,81 m/s^2`r`rBalandlik h da:  g = G*M / (R+h)^2"
$e9.TextFrame.TextRange.Font.Size = 22
$e9.TextFrame.TextRange.Font.Color.RGB = $colorWhite

# 10. g balandlik bilan o'zgarishi - oddiy grafik
$s10 = Add-Slide -Title "g ning balandlik bilan o'zgarishi"
# o'qlar
$ax = $s10.Shapes.AddLine(150, 460, 800, 460)
$ax.Line.ForeColor.RGB = $colorWhite; $ax.Line.Weight = 2; $ax.Line.EndArrowheadStyle = 2
$ay = $s10.Shapes.AddLine(150, 460, 150, 140)
$ay.Line.ForeColor.RGB = $colorWhite; $ay.Line.Weight = 2; $ay.Line.EndArrowheadStyle = 2
# yorliqlar
$lx = $s10.Shapes.AddTextbox(1, 720, 470, 100, 30)
$lx.TextFrame.TextRange.Text = "h (km)"
$lx.TextFrame.TextRange.Font.Color.RGB = $colorWhite
$lx.TextFrame.TextRange.Font.Size = 18
$ly = $s10.Shapes.AddTextbox(1, 80, 120, 120, 30)
$ly.TextFrame.TextRange.Text = "g (m/s^2)"
$ly.TextFrame.TextRange.Font.Color.RGB = $colorWhite
$ly.TextFrame.TextRange.Font.Size = 18

# Egri chiziq segmentlar bilan
$pts = @(@(150,160),@(220,200),@(300,250),@(400,300),@(520,350),@(660,400),@(800,440))
for ($i = 0; $i -lt $pts.Count - 1; $i++) {
    $seg = $s10.Shapes.AddLine($pts[$i][0], $pts[$i][1], $pts[$i+1][0], $pts[$i+1][1])
    $seg.Line.ForeColor.RGB = $colorAccent
    $seg.Line.Weight = 3
}
# Belgilar
$lp1 = $s10.Shapes.AddTextbox(1, 165, 145, 200, 25)
$lp1.TextFrame.TextRange.Text = "9,81 (sirt)"
$lp1.TextFrame.TextRange.Font.Color.RGB = $colorRed; $lp1.TextFrame.TextRange.Font.Size = 16; $lp1.TextFrame.TextRange.Font.Bold = $true
$lp2 = $s10.Shapes.AddTextbox(1, 410, 285, 200, 25)
$lp2.TextFrame.TextRange.Text = "5,7 (5000 km)"
$lp2.TextFrame.TextRange.Font.Color.RGB = $colorRed; $lp2.TextFrame.TextRange.Font.Size = 16; $lp2.TextFrame.TextRange.Font.Bold = $true

$nt = $s10.Shapes.AddTextbox(1, 60, 490, 840, 30)
$nt.TextFrame.TextRange.Text = "Balandlik oshgani sari g qiymati kamayadi."
$nt.TextFrame.TextRange.Font.Color.RGB = $colorWhite; $nt.TextFrame.TextRange.Font.Size = 20
$nt.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# 11. Potensial
$s11 = Add-Slide -Title "6. Gravitatsion potensial" -Body "Gravitatsiya maydoni potensiali - birlik massali jismning maydondagi potensial energiyasi:"
Add-Formula -Slide $s11 -Text "ϕ = - G * M / r" -Top 180 | Out-Null
$mt = $s11.Shapes.AddTextbox(1, 60, 270, 840, 40)
$mt.TextFrame.TextRange.Text = "Potensial energiya:"
$mt.TextFrame.TextRange.Font.Size = 22; $mt.TextFrame.TextRange.Font.Color.RGB = $colorWhite
Add-Formula -Slide $s11 -Text "Ep = - G * M * m / r" -Top 320 | Out-Null
$nt2 = $s11.Shapes.AddTextbox(1, 60, 420, 840, 80)
$nt2.TextFrame.TextRange.Text = "Manfiy ishora - tortishish kuchi tortuvchi xarakterga ega ekanligini bildiradi. Cheksiz uzoqda Ep = 0 deb qabul qilinadi."
$nt2.TextFrame.TextRange.Font.Size = 20; $nt2.TextFrame.TextRange.Font.Color.RGB = $colorWhite

# 12. Kosmik tezliklar
$s12 = Add-Slide -Title "7. Kosmik tezliklar"
$kc1Title = $s12.Shapes.AddTextbox(1, 60, 120, 400, 40)
$kc1Title.TextFrame.TextRange.Text = "I kosmik tezlik"
$kc1Title.TextFrame.TextRange.Font.Size = 26; $kc1Title.TextFrame.TextRange.Font.Bold = $true; $kc1Title.TextFrame.TextRange.Font.Color.RGB = $colorAccent

$kc1Desc = $s12.Shapes.AddTextbox(1, 60, 165, 400, 80)
$kc1Desc.TextFrame.TextRange.Text = "Yer atrofida aylanma orbitada harakat uchun:"
$kc1Desc.TextFrame.TextRange.Font.Size = 18; $kc1Desc.TextFrame.TextRange.Font.Color.RGB = $colorWhite

$f1 = $s12.Shapes.AddShape($msoShapeRectangle, 60, 240, 400, 60)
$f1.Fill.ForeColor.RGB = $colorBox; $f1.Line.ForeColor.RGB = $colorAccent; $f1.Line.Weight = 2
$f1.TextFrame.TextRange.Text = "v1 = √(g*R) ≈ 7,9 km/s"
$f1.TextFrame.TextRange.Font.Size = 22; $f1.TextFrame.TextRange.Font.Bold = $true; $f1.TextFrame.TextRange.Font.Color.RGB = $colorWhite

$kc2Title = $s12.Shapes.AddTextbox(1, 500, 120, 400, 40)
$kc2Title.TextFrame.TextRange.Text = "II kosmik tezlik"
$kc2Title.TextFrame.TextRange.Font.Size = 26; $kc2Title.TextFrame.TextRange.Font.Bold = $true; $kc2Title.TextFrame.TextRange.Font.Color.RGB = $colorAccent

$kc2Desc = $s12.Shapes.AddTextbox(1, 500, 165, 400, 80)
$kc2Desc.TextFrame.TextRange.Text = "Yer tortish kuchini yengib chiqib ketish:"
$kc2Desc.TextFrame.TextRange.Font.Size = 18; $kc2Desc.TextFrame.TextRange.Font.Color.RGB = $colorWhite

$f2 = $s12.Shapes.AddShape($msoShapeRectangle, 500, 240, 400, 60)
$f2.Fill.ForeColor.RGB = $colorBox; $f2.Line.ForeColor.RGB = $colorAccent; $f2.Line.Weight = 2
$f2.TextFrame.TextRange.Text = "v2 = √(2*g*R) ≈ 11,2 km/s"
$f2.TextFrame.TextRange.Font.Size = 22; $f2.TextFrame.TextRange.Font.Bold = $true; $f2.TextFrame.TextRange.Font.Color.RGB = $colorWhite

$f3desc = $s12.Shapes.AddTextbox(1, 60, 380, 840, 80)
$f3desc.TextFrame.TextRange.Text = "III kosmik tezlik - Quyosh sistemasidan chiqib ketish: ≈ 16,7 km/s"
$f3desc.TextFrame.TextRange.Font.Size = 22; $f3desc.TextFrame.TextRange.Font.Color.RGB = $colorWhite
$f3desc.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# 13. Sun'iy yo'ldosh
$s13 = Add-Slide -Title "Sun'iy yo'ldosh orbitasi"
# Yer
$yer = $s13.Shapes.AddShape($msoShapeOval, 410, 240, 140, 140)
$yer.Fill.ForeColor.RGB = $colorBlue
$yer.TextFrame.TextRange.Text = "Yer"
$yer.TextFrame.TextRange.Font.Size = 22; $yer.TextFrame.TextRange.Font.Bold = $true; $yer.TextFrame.TextRange.Font.Color.RGB = $colorWhite

# Orbita 1
$orb1 = $s13.Shapes.AddShape($msoShapeOval, 250, 200, 460, 220)
$orb1.Fill.Visible = 0
$orb1.Line.ForeColor.RGB = $colorAccent; $orb1.Line.Weight = 2; $orb1.Line.DashStyle = 4

# Orbita 2
$orb2 = $s13.Shapes.AddShape($msoShapeOval, 200, 170, 560, 280)
$orb2.Fill.Visible = 0
$orb2.Line.ForeColor.RGB = $colorGray; $orb2.Line.Weight = 1.5; $orb2.Line.DashStyle = 4

# Yo'ldoshlar
$y1 = $s13.Shapes.AddShape($msoShapeOval, 700, 305, 20, 20)
$y1.Fill.ForeColor.RGB = $colorRed
$y2 = $s13.Shapes.AddShape($msoShapeOval, 470, 165, 16, 16)
$y2.Fill.ForeColor.RGB = $colorPurple

$y1lbl = $s13.Shapes.AddTextbox(1, 725, 295, 150, 30)
$y1lbl.TextFrame.TextRange.Text = "Yo'ldosh"
$y1lbl.TextFrame.TextRange.Font.Color.RGB = $colorWhite; $y1lbl.TextFrame.TextRange.Font.Size = 16

$nb = $s13.Shapes.AddTextbox(1, 60, 470, 840, 50)
$nb.TextFrame.TextRange.Text = "Markazga intilma tezlanish gravitatsiya kuchi tomonidan ta'minlanadi."
$nb.TextFrame.TextRange.Font.Color.RGB = $colorWhite; $nb.TextFrame.TextRange.Font.Size = 20
$nb.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# 14. Amaliy ahamiyati
$body14 = "Astronomiya: sayyoralar va galaktikalar harakati`r`rKosmonavtika: raketalar uchirish, orbita hisoblari`r`rGPS tizimlari: aniq joylashuvni aniqlash`r`rGeologiya: yer osti konlarini qidirish (gravimetriya)`r`rAviatsiya: samolyotlarning balandligi`r`rTexnika: binolar, ko'priklar qurilishida og'irlik kuchi"
Add-Slide -Title "8. Amaliy ahamiyati" -Body $body14 | Out-Null

# 15. Xulosa
$body15 = "- Gravitatsiya - tabiatdagi eng universal kuch.`r- Har bir massali jism atrofida gravitatsiya maydoni mavjud.`r- Maydon Nyutonning butun olam tortishish qonuni bilan tavsiflanadi.`r- Maydon kuchlanganligi g = GM/r^2 formula bilan aniqlanadi.`r- Gravitatsiya kosmik harakat va kundalik hayotning asosidir."
$s15 = Add-Slide -Title "Xulosa" -Body $body15
Add-Formula -Slide $s15 -Text "F = G * m1*m2 / r^2" -Top 430 | Out-Null

# 16. Rahmat
$s16 = Add-Slide -Title "E'TIBORINGIZ UCHUN RAHMAT!" -Body "Savollar bormi?" -IsTitle $true
$pl = $s16.Shapes.AddShape($msoShapeOval, 410, 360, 140, 140)
$pl.Fill.ForeColor.RGB = $colorAccent
$pl.Line.ForeColor.RGB = $colorWhite
$ring = $s16.Shapes.AddShape($msoShapeOval, 330, 410, 300, 50)
$ring.Fill.Visible = 0
$ring.Line.ForeColor.RGB = $colorWhite; $ring.Line.Weight = 3

# Saqlash
$out = "C:\Users\Sardor\Documents\yyy\Gravitatsiya_maydoni.pptx"
if (Test-Path $out) { Remove-Item $out -Force }
$pres.SaveAs($out, 24)  # 24 = ppSaveAsOpenXMLPresentation
$pres.Close()
$ppt.Quit()

Write-Output "TAYYOR: $out"
