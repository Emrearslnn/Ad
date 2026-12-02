Attribute VB_Name = "PotaTakip"
'=====================================================================
'  POTA TAKÝP RAPORU - DÖKÜM RAPORUNDAN OTOMATÝK VERÝ ÇEKME
'
'  PotaTakipVeriYenile   : "SLAB" döküm raporu dosyasýndaki tandiþ
'                          sayfalarýný okur, Pota Takip Raporu'nda
'                          olmayan dökümleri tablonun altýna ekler,
'                          var olan satýrlardaki BOÞ hücreleri doldurur.
'  VeriYenileButonuEkle  : Pota takip sayfasýna "VERÝ YENÝLE" butonu koyar
'                          (bir kez çalýþtýrmanýz yeterli).
'  DokumRaporunaKapatmaListesiEkle :
'                          "Pota Kapatma Nedeni" sayfasýndaki seçenekleri
'                          döküm raporundaki POTA KAPATMA NEDENÝ sütununa
'                          açýlýr liste olarak ekler (her ay yeni dosyada
'                          bir kez çalýþtýrýn).
'
'  - Makro Pota Takip Raporu dosyasýna eklenir (.xlsm olarak kaydedin).
'  - Döküm raporu (ör. "12-ARALIK 2026 SLAB.xlsx") açýksa oradan okur,
'    kapalýysa son seçilen klasörde o ayýn dosyasýný bulup salt-okunur
'    açar, bulamazsa dosya seçtirir. Seçilen yol hatýrlanýr.
'  - Döküm, raporda "Pota No" girilmiþse yapýlmýþ sayýlýr; Pota No'su
'    boþ olan (henüz dökülmemiþ) satýrlar alýnmaz.
'  - Operatörün elle yazdýðý dolu hücrelerin üzerine yazýlmaz.
'    (Tek istisna: Pota Kapatma Nedeni "Normal" iken döküm raporunda
'    baþka bir neden yazýlmýþsa güncellenir.)
'=====================================================================
Option Explicit

'==================== AYARLAR ====================
Private Const HEDEF_SAYFA As String = "Pota Takip Raporu 2026"
Private Const HEDEF_ILK_SATIR As Long = 3       ' baþlýklar 1-2. satýrda
' Pota Takip Raporu kolonlarý (A=1, B=2, ...)
Private Const K_TARIH As Long = 1            ' A  TARÝH
Private Const K_TANDIS_SIRA As Long = 2      ' B  TANDÝÞ SIRA NO (TS0646)
Private Const K_ARABA As Long = 3            ' C  TANDÝÞ ARABASI NO
Private Const K_TANDIS_NO As Long = 4        ' D  TANDÝÞ NO
Private Const K_DOKUM_NO As Long = 5         ' E  DÖKÜM NO
Private Const K_DOKUM_SIRA As Long = 6       ' F  TANDÝÞTEKÝ DÖKÜM SIRASI
Private Const K_MAKINE As Long = 7           ' G  DÖKÜM MAKÝNESÝ
Private Const K_POTA_NO As Long = 8          ' H  POTA NO
Private Const K_TARET As Long = 9            ' I  TARET KOL NO
Private Const K_ACILMA As Long = 10          ' J  POTA AÇILMA DURUMU (K/B)
Private Const K_SOKET As Long = 11           ' K  POTA HAVA SOKETÝ
Private Const K_VARYOK As Long = 12          ' L  VAR / YOK
Private Const K_SENSOR As Long = 13          ' M  SENSÖR / OPERATÖR
Private Const K_KALAN As Long = 14           ' N  KALAN MÝKTAR
Private Const K_NEDEN As Long = 15           ' O  POTA KAPATMA NEDENÝ
Private Const K_SON As Long = 16             ' P  AÇIKLAMA (dokunulmaz)

Private Const DOKUM_MAKINESI As String = "SLAB"
Private Const SOKET_VARSAYILAN As String = "TAKILDI"   ' boþ býrakmak için ""
Private Const NEDEN_VARSAYILAN As String = "Normal"
' Pota takipteki son tarihten kaç gün geriye kadar döküm raporu sayfasý taransýn
Private Const GERI_GUN As Long = 1
' Döküm raporu dosya adýnda aranacak kelime
Private Const KAYNAK_ANAHTAR As String = "SLAB"
Private Const YOL_ADI As String = "PotaTakip_DokumRaporuYolu"
' Açýlýr liste seçeneklerinin okunduðu sayfa (Pota Takip dosyasýnda, A sütunu)
Private Const LISTE_SAYFA As String = "Pota Kapatma Nedeni"
' Döküm raporunda listenin saklanacaðý gizli sayfa ve ad
Private Const LISTE_GIZLI_SAYFA As String = "Listeler"
Private Const LISTE_ADI As String = "PotaKapatmaListesi"
' True: listede olmayan deðer yazýlamaz / False: uyarý verir ama yazdýrýr
Private Const LISTE_ZORUNLU As Boolean = True
'=================================================

Private mEklenen As Long
Private mGuncellenen As Long

'=====================================================================
'  ANA MAKRO
'=====================================================================
Public Sub PotaTakipVeriYenile()
    Dim wsH As Worksheet, wbK As Workbook, ws As Worksheet
    Dim ac As Boolean, hataVar As Boolean
    Dim mevcut As Object, siraTandis As Object, siraAraba As Object
    Dim sonSatir As Long, r As Long, sonTarih As Date, t As Variant
    Dim anahtar As String, sayfaSay As Long, eskiHesap As Long

    On Error Resume Next
    Set wsH = ThisWorkbook.Worksheets(HEDEF_SAYFA)
    On Error GoTo 0
    If wsH Is Nothing Then Set wsH = ActiveSheet

    eskiHesap = Application.Calculation
    On Error GoTo Hata
    Set wbK = KaynakAc(ac)
    If wbK Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' filtre açýksa tüm satýrlarý göster (son satýr doðru bulunsun)
    On Error Resume Next
    If wsH.FilterMode Then wsH.ShowAllData
    If wsH.ListObjects.Count > 0 Then
        If wsH.ListObjects(1).AutoFilter.FilterMode Then wsH.ListObjects(1).AutoFilter.ShowAllData
    End If
    On Error GoTo Hata

    ' --- Pota takipteki mevcut dökümler ---
    Set mevcut = CreateObject("Scripting.Dictionary")
    Set siraTandis = CreateObject("Scripting.Dictionary")
    Set siraAraba = CreateObject("Scripting.Dictionary")
    sonSatir = SonDoluSatir(wsH)
    For r = HEDEF_ILK_SATIR To sonSatir
        anahtar = UCase$(Txt(wsH.Cells(r, K_DOKUM_NO).Value))
        If anahtar <> "" Then mevcut(anahtar) = r
        t = TarihCevir(wsH.Cells(r, K_TARIH).Value)
        If Not IsEmpty(t) Then
            If CDate(t) > sonTarih Then sonTarih = CDate(t)
        End If
        anahtar = UCase$(Txt(wsH.Cells(r, K_TANDIS_SIRA).Value))
        If anahtar <> "" Then
            If Txt(wsH.Cells(r, K_TANDIS_NO).Value) <> "" Then siraTandis(anahtar) = wsH.Cells(r, K_TANDIS_NO).Value
            If Txt(wsH.Cells(r, K_ARABA).Value) <> "" Then siraAraba(anahtar) = wsH.Cells(r, K_ARABA).Value
        End If
    Next r

    mEklenen = 0: mGuncellenen = 0
    For Each ws In wbK.Worksheets
        If SayfaIsle(ws, wsH, mevcut, siraTandis, siraAraba, sonTarih) Then sayfaSay = sayfaSay + 1
    Next ws

Bitis:
    On Error Resume Next
    If ac Then wbK.Close SaveChanges:=False
    Application.Calculation = eskiHesap
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
    On Error GoTo 0
    If hataVar Then Exit Sub
    MsgBox "Veri yenileme tamamland" & ChrW(305) & "." & vbCrLf & vbCrLf & _
           "Taranan tandi" & ChrW(351) & " sayfas" & ChrW(305) & ": " & sayfaSay & vbCrLf & _
           "Yeni eklenen d" & ChrW(246) & "k" & ChrW(252) & "m: " & mEklenen & vbCrLf & _
           "Bo" & ChrW(351) & " h" & ChrW(252) & "cresi doldurulan d" & ChrW(246) & "k" & ChrW(252) & "m: " & mGuncellenen, _
           vbInformation, "Pota Takip"
    Exit Sub
Hata:
    MsgBox "Hata: " & Err.Description, vbCritical, "Pota Takip"
    hataVar = True
    Resume Bitis
End Sub

'=====================================================================
'  TEK BÝR TANDÝÞ SAYFASINI ÝÞLE
'=====================================================================
Private Function SayfaIsle(ws As Worksheet, wsH As Worksheet, mevcut As Object, _
                           siraTandis As Object, siraAraba As Object, sonTarih As Date) As Boolean
    Dim a As Variant, nR As Long, nC As Long, hR As Long, c As Long, r As Long
    Dim cSira As Long, cDokum As Long, cPota As Long, cAcilma As Long
    Dim cSensor As Long, cTaret As Long, cNeden As Long, cKalan As Long
    Dim tarih As Variant, tsNo As String, araba As Variant, tandisNo As Variant
    Dim son As Long, dNo As String, v(1 To 15) As Variant, p As Long, s As String
    Dim hedefR As Long

    If ws.Visible <> xlSheetVisible Then Exit Function
    nR = 40: nC = 200
    a = ws.Range("A1").Resize(nR, nC).Value

    ' tablo baþlýk satýrý = "Döküm No" yazan satýr
    hR = EtiketBul(a, "DOKUMNO", c, False)
    If hR = 0 Then Exit Function

    cDokum = c
    cSira = KolonBul(a, hR, "SIRANO", False)
    cPota = KolonBul(a, hR, "POTANO", False)
    cAcilma = KolonBul(a, hR, "POTAACILMA", True)
    cSensor = KolonBul(a, hR, "SENSORKAPATMA", True)
    cTaret = KolonBul(a, hR, "TARETKOLNO", False)
    cNeden = KolonBul(a, hR, "POTAKAPATMANEDENI", True)
    cKalan = KolonBul(a, hR, "POTADAKALAN", True)
    If cPota = 0 Then Exit Function

    ' --- sayfa üst bilgileri ---
    tarih = TarihCevir(UstBilgi(ws, a, "TARIH"))
    If IsEmpty(tarih) Then tarih = TarihCevir(ws.Name)
    tsNo = UCase$(Txt(UstBilgi(ws, a, "TANDISSIRASI")))
    If tsNo = "" Then tsNo = TsBul(ws.Name)
    ' "Döküme Giren Tandiþ Arabasý No" / "Giren Tandiþ Arabasý No" vb.
    araba = UstBilgi(ws, a, "TANDISARABASINO", True)
    ' "Döküme Giren Tandiþ No" / "Tandiþ No"
    tandisNo = UstBilgi(ws, a, "TANDISNO", True)
    If IsEmpty(tandisNo) And tsNo <> "" Then
        If siraTandis.exists(UCase$(tsNo)) Then tandisNo = siraTandis(UCase$(tsNo))
    End If
    If IsEmpty(araba) And tsNo <> "" Then
        If siraAraba.exists(UCase$(tsNo)) Then araba = siraAraba(UCase$(tsNo))
    End If

    ' sadece son tarihten (GERI_GUN gün öncesinden) sonraki sayfalar
    If Not IsEmpty(tarih) And sonTarih > 0 Then
        If CDate(tarih) < sonTarih - GERI_GUN Then Exit Function
    End If
    SayfaIsle = True

    son = ws.Cells(ws.Rows.Count, cDokum).End(xlUp).Row
    For r = hR + 1 To son
        dNo = UCase$(Txt(ws.Cells(r, cDokum).Value))
        If Len(dNo) < 3 Or Not dNo Like "*#*" Then GoTo Sonraki
        If Txt(ws.Cells(r, cPota).Value) = "" Then GoTo Sonraki   ' henüz dökülmedi

        Erase v
        v(K_TARIH) = tarih
        v(K_TANDIS_SIRA) = tsNo
        v(K_ARABA) = SayiYap(araba)
        v(K_TANDIS_NO) = SayiYap(tandisNo)
        v(K_DOKUM_NO) = dNo
        If cSira > 0 Then v(K_DOKUM_SIRA) = SayiYap(ws.Cells(r, cSira).Value)
        v(K_MAKINE) = DOKUM_MAKINESI
        v(K_POTA_NO) = SayiYap(ws.Cells(r, cPota).Value)
        If cTaret > 0 Then v(K_TARET) = SayiYap(ws.Cells(r, cTaret).Value)
        If SOKET_VARSAYILAN <> "" Then v(K_SOKET) = SOKET_VARSAYILAN

        ' "K-VAR" -> J = K , L = VAR
        If cAcilma > 0 Then
            s = UCase$(Txt(ws.Cells(r, cAcilma).Value))
            p = InStr(s, "-")
            If p > 0 Then
                v(K_ACILMA) = Trim$(Left$(s, p - 1))
                v(K_VARYOK) = Trim$(Mid$(s, p + 1))
            ElseIf s = "VAR" Or s = "YOK" Then
                v(K_VARYOK) = s
            ElseIf s <> "" Then
                v(K_ACILMA) = s
            End If
        End If

        If cSensor > 0 Then
            s = Norm(ws.Cells(r, cSensor).Value)
            If Left$(s, 2) = "OP" Then
                v(K_SENSOR) = "OPERAT" & ChrW(214) & "R"
            ElseIf Left$(s, 3) = "SEN" Then
                v(K_SENSOR) = "SENS" & ChrW(214) & "R"
            ElseIf s <> "" Then
                v(K_SENSOR) = Txt(ws.Cells(r, cSensor).Value)
            End If
        End If

        If cKalan > 0 Then v(K_KALAN) = SayiYap(ws.Cells(r, cKalan).Value)
        If cNeden > 0 Then v(K_NEDEN) = Txt(ws.Cells(r, cNeden).Value)

        If mevcut.exists(dNo) Then
            If SatirGuncelle(wsH, CLng(mevcut(dNo)), v) Then mGuncellenen = mGuncellenen + 1
        Else
            If IsEmpty(v(K_NEDEN)) Or CStr(v(K_NEDEN)) = "" Then v(K_NEDEN) = NEDEN_VARSAYILAN
            hedefR = YeniSatir(wsH)
            SatirGuncelle wsH, hedefR, v
            mevcut(dNo) = hedefR
            mEklenen = mEklenen + 1
        End If
Sonraki:
    Next r
End Function

'---------------------------------------------------------------------
' Boþ hücreleri doldurur; dolu hücreye dokunmaz.
'---------------------------------------------------------------------
Private Function SatirGuncelle(ws As Worksheet, r As Long, v() As Variant) As Boolean
    Dim c As Long, mevcutDeger As String
    For c = K_TARIH To K_NEDEN
        If Not IsEmpty(v(c)) Then
            If CStr(v(c)) <> "" Then
                mevcutDeger = Txt(ws.Cells(r, c).Value)
                If mevcutDeger = "" Then
                    ws.Cells(r, c).Value = v(c)
                    SatirGuncelle = True
                ElseIf c = K_NEDEN Then
                    If StrComp(mevcutDeger, NEDEN_VARSAYILAN, vbTextCompare) = 0 And _
                       StrComp(CStr(v(c)), NEDEN_VARSAYILAN, vbTextCompare) <> 0 Then
                        ws.Cells(r, c).Value = v(c)
                        SatirGuncelle = True
                    End If
                End If
            End If
        End If
    Next c
End Function

'---------------------------------------------------------------------
' Tablonun altýna yeni satýr açar (biçimi üst satýrdan alýr)
'---------------------------------------------------------------------
Private Function YeniSatir(ws As Worksheet) As Long
    Dim r As Long, lo As ListObject, loSon As Long
    r = SonDoluSatir(ws) + 1
    If r < HEDEF_ILK_SATIR Then r = HEDEF_ILK_SATIR

    If ws.ListObjects.Count > 0 Then Set lo = ws.ListObjects(1)
    If Not lo Is Nothing Then
        loSon = lo.Range.Row + lo.Range.Rows.Count - 1
        If r > loSon Then lo.Resize lo.Range.Resize(r - lo.Range.Row + 1)
    ElseIf r > HEDEF_ILK_SATIR Then
        ws.Range(ws.Cells(r - 1, 1), ws.Cells(r - 1, K_SON)).Copy
        ws.Range(ws.Cells(r, 1), ws.Cells(r, K_SON)).PasteSpecial xlPasteFormats
        Application.CutCopyMode = False
    End If
    YeniSatir = r
End Function

Private Function SonDoluSatir(ws As Worksheet) As Long
    Dim c As Variant, r As Long, m As Long
    For Each c In Array(K_TARIH, K_DOKUM_NO, K_POTA_NO)
        r = ws.Cells(ws.Rows.Count, CLng(c)).End(xlUp).Row
        If r > m Then m = r
    Next c
    ' tablo içindeki boþ satýrlar için: veri olan son satýra geri in
    Do While m >= HEDEF_ILK_SATIR
        If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(m, 1), ws.Cells(m, K_SOKET))) > 0 Then Exit Do
        m = m - 1
    Loop
    If m < HEDEF_ILK_SATIR - 1 Then m = HEDEF_ILK_SATIR - 1
    SonDoluSatir = m
End Function

'=====================================================================
'  DÖKÜM RAPORU DOSYASINI BUL / AÇ
'=====================================================================
Private Function KaynakAc(ByRef acildi As Boolean, Optional ByVal saltOkunur As Boolean = True) As Workbook
    Dim wb As Workbook, yol As String, klasor As String
    Dim f As String, aday As Workbook, secim As Variant

    acildi = False

    ' 1) Açýk dosyalar
    For Each wb In Application.Workbooks
        If Not wb Is ThisWorkbook Then
            If InStr(1, Norm(wb.Name), Norm(KAYNAK_ANAHTAR)) > 0 Then
                If BuAyinDosyasi(wb.Name) Then Set KaynakAc = wb: Exit Function
                If aday Is Nothing Then Set aday = wb
            End If
        End If
    Next wb
    If Not aday Is Nothing Then Set KaynakAc = aday: Exit Function

    ' 2) Hatýrlanan klasörde bu ayýn dosyasý
    yol = YolOku()
    If yol <> "" Then
        klasor = Left$(yol, InStrRev(yol, "\"))
        On Error Resume Next
        If klasor <> "" Then
            f = Dir(klasor & "*" & KAYNAK_ANAHTAR & "*.xls*")
            Do While f <> ""
                If BuAyinDosyasi(f) Then
                    yol = klasor & f
                    Exit Do
                End If
                f = Dir()
            Loop
        End If
        If Dir(yol) = "" Then yol = ""
        If Err.Number <> 0 Then yol = ""
        Err.Clear
        On Error GoTo 0
    End If

    ' 3) Kullanýcýya seçtir
    If yol = "" Then
        secim = Application.GetOpenFilename("Excel (*.xls*), *.xls*", , _
                "D" & ChrW(246) & "k" & ChrW(252) & "m raporu dosyas" & ChrW(305) & "n" & ChrW(305) & " se" & ChrW(231) & "in")
        If VarType(secim) = vbBoolean Then Exit Function
        yol = CStr(secim)
    End If

    YolYaz yol
    Application.ScreenUpdating = False
    Set KaynakAc = Workbooks.Open(Filename:=yol, UpdateLinks:=0, ReadOnly:=saltOkunur, AddToMru:=False)
    acildi = True
    ThisWorkbook.Activate
End Function

Private Function YolOku() As String
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names(YOL_ADI).RefersTo
    On Error GoTo 0
    If Len(s) > 3 Then YolOku = Replace(Mid$(s, 3, Len(s) - 3), """""", """")
End Function

Private Sub YolYaz(ByVal yol As String)
    On Error Resume Next
    ThisWorkbook.Names(YOL_ADI).Delete
    ThisWorkbook.Names.Add Name:=YOL_ADI, RefersTo:="=""" & yol & """", Visible:=False
End Sub

' "12-ARALIK 2026 SLAB.xlsx" / "01-OCAK 2027 SLAB.xlsm" gibi bu ayýn dosyasý mý?
Private Function BuAyinDosyasi(ByVal ad As String) As Boolean
    Dim n As String, ek As String
    n = Norm(DosyaKok(ad))
    ek = AyAdi(Month(Date)) & Year(Date) & KAYNAK_ANAHTAR
    BuAyinDosyasi = (n = Norm(Month(Date) & ek)) Or (n = Norm(Format(Month(Date), "00") & ek))
End Function

Private Function DosyaKok(ByVal ad As String) As String
    If InStrRev(ad, ".") > 0 Then ad = Left$(ad, InStrRev(ad, ".") - 1)
    DosyaKok = ad
End Function

Private Function AyAdi(ByVal m As Long) As String
    AyAdi = Choose(m, "OCAK", "SUBAT", "MART", "NISAN", "MAYIS", "HAZIRAN", _
                      "TEMMUZ", "AGUSTOS", "EYLUL", "EKIM", "KASIM", "ARALIK")
End Function

'=====================================================================
'  YARDIMCILAR
'=====================================================================
' Dizide normalize edilmiþ etiketi arar; satýr no döner, kolonu c'ye yazar
Private Function EtiketBul(a As Variant, ByVal etiket As String, ByRef c As Long, _
                           ByVal onEk As Boolean, Optional ByVal sonEk As Boolean = False) As Long
    Dim r As Long, j As Long, s As String
    For r = 1 To UBound(a, 1)
        For j = 1 To UBound(a, 2)
            If Not IsError(a(r, j)) Then
                If Not IsEmpty(a(r, j)) Then
                    s = Norm(a(r, j))
                    If s = etiket Or (onEk And Left$(s, Len(etiket)) = etiket) _
                       Or (sonEk And Right$(s, Len(etiket)) = etiket) Then
                        EtiketBul = r: c = j: Exit Function
                    End If
                End If
            End If
        Next j
    Next r
End Function

' Baþlýk satýrý ve bir üst/alt satýrda kolon baþlýðýný arar
Private Function KolonBul(a As Variant, ByVal hR As Long, ByVal etiket As String, _
                          ByVal onEk As Boolean) As Long
    Dim r As Long, j As Long, s As String
    For r = hR - 1 To hR + 1
        If r >= 1 And r <= UBound(a, 1) Then
            For j = 1 To UBound(a, 2)
                If Not IsError(a(r, j)) Then
                    s = Norm(a(r, j))
                    If s <> "" Then
                        If s = etiket Or (onEk And Left$(s, Len(etiket)) = etiket) Then
                            KolonBul = j: Exit Function
                        End If
                    End If
                End If
            Next j
        End If
    Next r
End Function

' Üst bilgi: etiketin hemen altýndaki (birleþtirilmiþ) hücre, boþsa saðýndaki
Private Function UstBilgi(ws As Worksheet, a As Variant, ByVal etiket As String, _
                          Optional ByVal sonEk As Boolean = False) As Variant
    Dim r As Long, c As Long, h As Range, v As Variant
    r = EtiketBul(a, etiket, c, False, sonEk)
    If r = 0 Then Exit Function
    Set h = ws.Cells(r, c).MergeArea
    v = h.Cells(1, 1).Offset(h.Rows.Count, 0).MergeArea.Cells(1, 1).Value
    If Txt(v) = "" Then
        v = h.Cells(1, 1).Offset(0, h.Columns.Count).MergeArea.Cells(1, 1).Value
    End If
    If Txt(v) = "" Then v = Empty
    UstBilgi = v
End Function

Private Function TarihCevir(ByVal v As Variant) As Variant
    Dim s As String, p() As String, i As Long, ch As String, buf As String
    If IsEmpty(v) Or IsError(v) Then Exit Function
    If VarType(v) = vbDate Then TarihCevir = DateValue(v): Exit Function
    If IsNumeric(v) Then
        If CDbl(v) > 30000 And CDbl(v) < 80000 Then TarihCevir = CDate(CLng(v))
        Exit Function
    End If
    ' metin içinden gg.aa.yyyy bul
    s = CStr(v)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Or ch = "." Or ch = "/" Then
            buf = buf & IIf(ch = "/", ".", ch)
        Else
            If buf Like "*#.*#.####*" Then Exit For
            buf = ""
        End If
    Next i
    If Not buf Like "*#.*#.####*" Then Exit Function
    p = Split(buf, ".")
    If UBound(p) < 2 Then Exit Function
    On Error Resume Next
    TarihCevir = DateSerial(CInt(Left$(p(2), 4)), CInt(p(1)), CInt(p(0)))
End Function

Private Function TsBul(ByVal s As String) As String
    Dim p As Long, i As Long
    p = InStr(1, s, "TS", vbTextCompare)
    If p = 0 Then Exit Function
    i = p + 2
    Do While i <= Len(s)
        If Not Mid$(s, i, 1) Like "#" Then Exit Do
        i = i + 1
    Loop
    If i > p + 2 Then TsBul = UCase$(Mid$(s, p, i - p))
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function SayiYap(ByVal v As Variant) As Variant
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If Txt(v) = "" Then Exit Function
    If IsNumeric(v) And VarType(v) = vbString Then
        SayiYap = CDbl(v)
    Else
        SayiYap = v
    End If
End Function

' Büyük harf, Türkçe karakterleri sadeleþtir, boþluk/iþaretleri at
Private Function Norm(ByVal v As Variant) As String
    Dim s As String, x As Variant
    If IsError(v) Or IsEmpty(v) Then Exit Function
    s = UCase$(CStr(v))
    s = Replace(s, ChrW(304), "I"): s = Replace(s, ChrW(305), "I")
    s = Replace(s, ChrW(350), "S"): s = Replace(s, ChrW(351), "S")
    s = Replace(s, ChrW(286), "G"): s = Replace(s, ChrW(287), "G")
    s = Replace(s, ChrW(220), "U"): s = Replace(s, ChrW(252), "U")
    s = Replace(s, ChrW(214), "O"): s = Replace(s, ChrW(246), "O")
    s = Replace(s, ChrW(199), "C"): s = Replace(s, ChrW(231), "C")
    For Each x In Array(" ", vbCr, vbLf, vbTab, Chr(160), ".", "-", "_", "(", ")", ":", "/")
        s = Replace(s, CStr(x), "")
    Next x
    Norm = s
End Function

'=====================================================================
'  BUTON
'=====================================================================
Public Sub VeriYenileButonuEkle()
    Dim ws As Worksheet, b As Object, hc As Range
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HEDEF_SAYFA)
    On Error GoTo 0
    If ws Is Nothing Then Set ws = ActiveSheet
    On Error Resume Next
    ws.Buttons("btnVeriYenile").Delete
    On Error GoTo 0
    Set hc = ws.Cells(1, K_SON + 1)
    Set b = ws.Buttons.Add(hc.Left + 5, hc.Top + 2, 120, 30)
    b.Name = "btnVeriYenile"
    b.Caption = "VER" & ChrW(304) & " YEN" & ChrW(304) & "LE"
    b.OnAction = "PotaTakipVeriYenile"
    b.Placement = xlFreeFloating
End Sub

'=====================================================================
'  DÖKÜM RAPORUNA "POTA KAPATMA NEDENÝ" AÇILIR LÝSTESÝ
'=====================================================================
Public Sub DokumRaporunaKapatmaListesiEkle()
    Dim wsL As Worksheet, wbK As Workbook, ws As Worksheet, wsG As Worksheet
    Dim ac As Boolean, liste As Object, r As Long, son As Long, s As String
    Dim a As Variant, hR As Long, c As Long, cN As Long, ilk As Long, sonR As Long
    Dim sayfaSay As Long, k As Variant, i As Long

    ' --- seçenekleri oku (tekrarlarý at) ---
    On Error Resume Next
    Set wsL = ThisWorkbook.Worksheets(LISTE_SAYFA)
    On Error GoTo 0
    If wsL Is Nothing Then
        MsgBox "'" & LISTE_SAYFA & "' sayfas" & ChrW(305) & " bulunamad" & ChrW(305) & ".", vbExclamation
        Exit Sub
    End If
    Set liste = CreateObject("Scripting.Dictionary")
    liste.CompareMode = vbTextCompare
    son = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
    For r = 2 To son
        s = Txt(wsL.Cells(r, 1).Value)
        If s <> "" And Not liste.exists(s) Then liste(s) = True
    Next r
    If liste.Count = 0 Then MsgBox "Liste bo" & ChrW(351) & ".", vbExclamation: Exit Sub

    On Error GoTo Hata
    Set wbK = KaynakAc(ac, False)
    If wbK Is Nothing Then Exit Sub
    If wbK.ReadOnly Then
        MsgBox "D" & ChrW(246) & "k" & ChrW(252) & "m raporu salt okunur a" & ChrW(231) & ChrW(305) & "k (ba" & ChrW(351) & "ka biri kullan" & ChrW(305) & "yor olabilir)." & vbCrLf & _
               "Dosyay" & ChrW(305) & " d" & ChrW(252) & "zenleme modunda a" & ChrW(231) & ChrW(305) & "p tekrar deneyin.", vbExclamation
        If ac Then wbK.Close False
        Exit Sub
    End If
    Application.ScreenUpdating = False

    ' --- gizli liste sayfasý + ad ---
    On Error Resume Next
    Set wsG = wbK.Worksheets(LISTE_GIZLI_SAYFA)
    On Error GoTo Hata
    If wsG Is Nothing Then
        Set wsG = wbK.Worksheets.Add(After:=wbK.Worksheets(wbK.Worksheets.Count))
        wsG.Name = LISTE_GIZLI_SAYFA
    End If
    wsG.Columns(1).ClearContents
    i = 0
    For Each k In liste.keys
        i = i + 1
        wsG.Cells(i, 1).Value = k
    Next k
    On Error Resume Next
    wbK.Names(LISTE_ADI).Delete
    On Error GoTo Hata
    wbK.Names.Add Name:=LISTE_ADI, RefersTo:="='" & wsG.Name & "'!$A$1:$A$" & i
    wsG.Visible = xlSheetVeryHidden

    ' --- her tandiþ sayfasýnda sütuna liste uygula ---
    For Each ws In wbK.Worksheets
        If ws.Name <> wsG.Name Then
            a = ws.Range("A1").Resize(40, 200).Value
            hR = EtiketBul(a, "DOKUMNO", c, False)
            If hR > 0 Then
                cN = KolonBul(a, hR, "POTAKAPATMANEDENI", True)
                If cN > 0 Then
                    ' ilk veri satýrý: Döküm No'da rakam olan ilk satýr
                    ilk = 0
                    For r = hR + 1 To hR + 10
                        If Txt(ws.Cells(r, c).Value) Like "*#*" Then ilk = r: Exit For
                    Next r
                    If ilk = 0 Then ilk = hR + 2
                    sonR = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
                    If sonR < ilk + 29 Then sonR = ilk + 29
                    With ws.Range(ws.Cells(ilk, cN), ws.Cells(sonR, cN)).Validation
                        .Delete
                        .Add Type:=xlValidateList, _
                             AlertStyle:=IIf(LISTE_ZORUNLU, xlValidAlertStop, xlValidAlertWarning), _
                             Operator:=xlBetween, Formula1:="=" & LISTE_ADI
                        .IgnoreBlank = True
                        .InCellDropdown = True
                        .ShowError = True
                        .ErrorTitle = "Pota Kapatma Nedeni"
                        .ErrorMessage = "L" & ChrW(252) & "tfen listeden se" & ChrW(231) & "in."
                    End With
                    sayfaSay = sayfaSay + 1
                End If
            End If
        End If
    Next ws

    wbK.Save
    If ac Then wbK.Close False
    Application.ScreenUpdating = True
    MsgBox "A" & ChrW(231) & ChrW(305) & "l" & ChrW(305) & "r liste " & sayfaSay & " sayfaya eklendi (" & i & " se" & ChrW(231) & "enek).", _
           vbInformation, "Pota Takip"
    Exit Sub
Hata:
    Application.ScreenUpdating = True
    MsgBox "Hata: " & Err.Description, vbCritical, "Pota Takip"
End Sub
