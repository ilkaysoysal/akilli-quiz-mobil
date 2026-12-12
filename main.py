import flet as ft
import docx
from docx.shared import RGBColor
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.table import Table
from docx.text.paragraph import Paragraph
import re
import json
import threading
import asyncio
import os
from google import genai
from google.genai import types

GEMINI_MODELLERI = [
    "gemini-2.5-flash",
    "gemini-2.0-flash"
]

async def main(page: ft.Page):
    page.title = "Akıllı Quiz & Sınav Asistanı"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.bgcolor = "#f4f6f9"
    page.padding = 0
    page.window.width = 410
    page.window.height = 820

    # Flet 1.0 Servisleri (SharedPreferences ve FilePicker)
    prefs = ft.SharedPreferences()
    file_picker = ft.FilePicker()
    page.services.extend([prefs, file_picker])

    kayitli_api = await prefs.get("gemini_api_key") or ""

    # Uygulama Durum Değişkenleri
    state = {
        "sorular": [],
        "yanlis_sorular": [],
        "mevcut_index": 0,
        "cevaplandi": False,
        "dogru_sayisi": 0,
        "yanlis_sayisi": 0,
        "sinav_modu": False,
        "kalan_saniye": 0,
        "gecen_saniye": 0,
        "sayac_aktif": False,
        "api_key": kayitli_api,
        "client": None
    }

    if state["api_key"]:
        try:
            state["client"] = genai.Client(api_key=state["api_key"])
        except Exception:
            state["api_key"] = ""

    # Yardımcı Bildirim Fonksiyonu
    def mesaj_goster(metin, renk="#2c3e50"):
        snack = ft.SnackBar(ft.Text(metin, color="white"), bgcolor=renk)
        page.show_dialog(snack)

    # Gemini JSON İstek Fonksiyonu
    def gemini_json_cagrisi(prompt, sema=None):
        son_hata = ""
        config_ayari = types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=sema
        ) if sema else types.GenerateContentConfig(
            response_mime_type="application/json"
        )

        for model_adi in GEMINI_MODELLERI:
            try:
                response = state["client"].models.generate_content(
                    model=model_adi,
                    contents=prompt,
                    config=config_ayari
                )
                if response and response.text:
                    temiz = response.text.strip()
                    if temiz.startswith("```"):
                        temiz = re.sub(r"^```(?:json)?\s*|\s*```$", "", temiz, flags=re.IGNORECASE).strip()
                    return json.loads(temiz)
            except Exception as e:
                son_hata = f"[{model_adi}]: {str(e)}"
                continue
        raise RuntimeError(f"Model yanıt vermedi.\n{son_hata}")

    # ---------------- ÜST BİLGİ VE SAYAÇ ----------------
    lbl_sayac = ft.Text("Soru: 0/0", color="white", weight=ft.FontWeight.BOLD, size=14)
    lbl_skor = ft.Text("✅ 0  |  ❌ 0  |  🏆 0p", color="#f1c40f", weight=ft.FontWeight.BOLD, size=13)
    lbl_sure = ft.Text("⏱️ 00:00", color="#1abc9c", weight=ft.FontWeight.BOLD, size=13)
    lbl_durum = ft.Text("Başlamak için Word (.docx) dosyası seçin.", color="#7f8c8d", italic=True, size=12)

    yukleme_halkasi = ft.ProgressRing(visible=False, width=24, height=24, stroke_width=3)

    def skor_guncelle():
        toplam = len(state["sorular"]) if state["sorular"] else 1
        puan = round((state["dogru_sayisi"] / toplam) * 100, 1)
        lbl_skor.value = f"✅ {state['dogru_sayisi']}  |  ❌ {state['yanlis_sayisi']}  |  🏆 {puan}p"
        page.update()

    async def zamanlayici_dongusu():
        while state["sayac_aktif"]:
            await asyncio.sleep(1)
            if not state["sayac_aktif"]:
                break
            if state["sinav_modu"]:
                dk, sn = divmod(state["kalan_saniye"], 60)
                lbl_sure.value = f"⏳ {dk:02d}:{sn:02d}"
                lbl_sure.color = "#e74c3c" if state["kalan_saniye"] <= 60 else "#1abc9c"
                page.update()
                if state["kalan_saniye"] <= 0:
                    state["sayac_aktif"] = False
                    mesaj_goster("Süre doldu! Sınav tamamlandı.", "#e74c3c")
                    sinavi_bitir(None)
                    break
                state["kalan_saniye"] -= 1
            else:
                dk, sn = divmod(state["gecen_saniye"], 60)
                lbl_sure.value = f"⏱️ {dk:02d}:{sn:02d}"
                lbl_sure.color = "#1abc9c"
                page.update()
                state["gecen_saniye"] += 1

    # ---------------- API ANAHTARI DİYALOĞU ----------------
    def api_penceresi_ac(e=None):
        txt_api = ft.TextField(
            label="Gemini API Anahtarı",
            value=state["api_key"],
            password=True,
            can_reveal_password=True,
            border_radius=8
        )

        async def kaydet(ev):
            anahtar = txt_api.value.strip()
            if not anahtar:
                mesaj_goster("Geçerli bir API anahtarı girin.", "#e74c3c")
                return
            try:
                state["client"] = genai.Client(api_key=anahtar)
                state["api_key"] = anahtar
                await prefs.set("gemini_api_key", anahtar)
                btn_api.icon_color = "#2ecc71"
                page.pop_dialog()
                mesaj_goster("Gemini API anahtarı kaydedildi!", "#27ae60")
                page.update()
            except Exception as ex:
                mesaj_goster(f"Hata: {ex}", "#e74c3c")

        dlg_api = ft.AlertDialog(
            title=ft.Text("🔑 Gemini API Ayarları", size=18, weight=ft.FontWeight.BOLD),
            content=ft.Column([
                ft.Text("Yapay zeka soru dönüştürme ve hata analizi için Google AI Studio anahtarınızı yapıştırın.", size=13),
                txt_api
            ], tight=True, spacing=12),
            actions=[
                ft.TextButton("İptal", on_click=lambda _: page.pop_dialog()),
                ft.Button("Kaydet", bgcolor="#2ecc71", color="white", on_click=kaydet)
            ]
        )
        page.show_dialog(dlg_api)

    # ---------------- WORD OKUMA VE AYRIŞTIRMA ----------------
    def word_metnini_oku(doc):
        satirlar = []
        for child in doc.element.body.iterchildren():
            if isinstance(child, CT_P):
                p = Paragraph(child, doc)
                if p.text.strip():
                    satirlar.append(p.text.strip())
            elif isinstance(child, CT_Tbl):
                table = Table(child, doc)
                for row in table.rows:
                    hucreler = []
                    onceki_cell = None
                    for cell in row.cells:
                        if cell._tc is onceki_cell:
                            continue
                        onceki_cell = cell._tc
                        c_metin = "\n".join([cp.text.strip() for cp in cell.paragraphs if cp.text.strip()])
                        if c_metin:
                            hucreler.append(c_metin)
                    if hucreler:
                        satirlar.append("\n".join(hucreler))
        for section in doc.sections:
            for p in section.footer.paragraphs:
                if p.text.strip():
                    satirlar.append(p.text.strip())
        return "\n".join(satirlar)

    def sorulari_ayristir_gelismis(metin):
        soru_basliklari = re.findall(r'(?:^|\n)\s*(?:Soru\s*)?(\d{1,3})\s*[\.\)\:\-]', metin, re.IGNORECASE)
        tahmini_toplam = len(set(soru_basliklari))

        toplu_cevaplar = {}
        anahtar_bolumu = metin[-2500:]
        anahtar_eslesmeleri = re.findall(r'\b(\d{1,3})\s*[\.\)\:\-\s]\s*([A-E])\b', anahtar_bolumu, re.IGNORECASE)
        if len(anahtar_eslesmeleri) >= 2:
            for no, cvp in anahtar_eslesmeleri:
                toplu_cevaplar[no] = cvp.upper()

        bloklar = re.split(r'(?=(?:^|\n)\s*(?:Soru\s*)?\d{1,3}\s*[\.\)\:\-]\s+)', metin, flags=re.IGNORECASE)
        ayristirilmis = []
        eksik_var_mi = False

        for blok in bloklar:
            blok = blok.strip()
            if not blok or len(blok) < 10:
                continue
            no_eslesme = re.match(r'^(?:Soru\s*)?(\d{1,3})\s*[\.\)\:\-]', blok, re.IGNORECASE)
            soru_no = no_eslesme.group(1) if no_eslesme else None

            if re.match(r'^(?:Cevap\s*Anahtarı|Yanıt\s*Anahtarı)', blok, re.IGNORECASE):
                continue

            cevap_eslesme = re.search(
                r'(?:Cevap|Doğru Cevap|Yanıt|Cvp|Doğru Şık)\s*[:\-\.\=]?\s*\(?([A-E])\)?',
                blok, re.IGNORECASE
            )
            if cevap_eslesme:
                dogru_cevap = cevap_eslesme.group(1).upper()
                soru_ve_siklar = blok[:cevap_eslesme.start()].strip()
            elif soru_no and soru_no in toplu_cevaplar:
                dogru_cevap = toplu_cevaplar[soru_no]
                soru_ve_siklar = blok
            else:
                if soru_no:
                    eksik_var_mi = True
                continue

            sik_deseni = r'(?:^|\n|\s+)\(?([A-Ea-e])[\)\.]\s*(.+?)(?=(?:\n|\s+)\(?[A-Ea-e][\)\.]\s*|$)'
            sik_eslesmeleri = list(re.finditer(sik_deseni, soru_ve_siklar, re.DOTALL))

            gecerli_siklar = []
            beklenen_harfler = ["A", "B", "C", "D", "E"]
            for eslesme in sik_eslesmeleri:
                harf = eslesme.group(1).upper()
                if not gecerli_siklar and harf == "A":
                    gecerli_siklar.append(eslesme)
                elif gecerli_siklar:
                    son_harf = gecerli_siklar[-1].group(1).upper()
                    if beklenen_harfler.index(harf) == beklenen_harfler.index(son_harf) + 1:
                        gecerli_siklar.append(eslesme)

            if len(gecerli_siklar) < 4:
                eksik_var_mi = True
                if len(gecerli_siklar) < 2:
                    continue

            soru_metni = soru_ve_siklar[:gecerli_siklar[0].start()].strip()
            soru_metni = re.sub(r'^(?:Soru\s*)?\d{1,3}\s*[\.\)\:\-]\s*', '', soru_metni, flags=re.IGNORECASE)

            siklar = {e.group(1).upper(): re.sub(r'\s+', ' ', e.group(2).strip()) for e in gecerli_siklar}
            if soru_metni and dogru_cevap in siklar:
                ayristirilmis.append({"soru": soru_metni, "siklar": siklar, "dogru": dogru_cevap})
            else:
                eksik_var_mi = True

        if tahmini_toplam > 0 and len(ayristirilmis) < tahmini_toplam:
            eksik_var_mi = True

        return ayristirilmis, eksik_var_mi, max(tahmini_toplam, len(ayristirilmis))

    # ---------------- MOD SEÇİM DİYALOĞU ----------------
    def mod_ve_sure_sec():
        state["dogru_sayisi"] = 0
        state["yanlis_sayisi"] = 0
        state["yanlis_sorular"] = []
        skor_guncelle()
        btn_yanlis_kaydet.disabled = True
        btn_sinavi_bitir.disabled = False
        btn_duzenli_kaydet.disabled = False

        varsayilan_dk = max(1, len(state["sorular"]) * 2)
        txt_dk = ft.TextField(label="Sınav Süresi (Dakika)", value=str(varsayilan_dk), keyboard_type=ft.KeyboardType.NUMBER)

        def sinav_baslat(ev):
            try:
                dk = max(1, int(txt_dk.value))
            except ValueError:
                dk = varsayilan_dk
            state["sinav_modu"] = True
            state["kalan_saniye"] = dk * 60
            state["sayac_aktif"] = True
            page.pop_dialog()
            page.update()
            page.run_task(zamanlayici_dongusu)

        def serbest_baslat(ev):
            state["sinav_modu"] = False
            state["gecen_saniye"] = 0
            state["sayac_aktif"] = True
            page.pop_dialog()
            page.update()
            page.run_task(zamanlayici_dongusu)

        dlg_mod = ft.AlertDialog(
            title=ft.Text("⏱️ Çalışma Modu Seçin", size=18, weight=ft.FontWeight.BOLD),
            content=ft.Column([
                ft.Text(f"Toplam {len(state['sorular'])} soru hazırlandı.", weight=ft.FontWeight.W_600),
                ft.Text("Süreli sınav modunda geri sayım başlar. Serbest modda kronometre ilerler.", size=13),
                txt_dk
            ], tight=True, spacing=10),
            actions=[
                ft.TextButton("Serbest Çalışma", on_click=serbest_baslat),
                ft.Button("Süreli Sınav Başlat", bgcolor="#2ecc71", color="white", on_click=sinav_baslat)
            ]
        )
        page.show_dialog(dlg_mod)

    # ---------------- AI İLE DÖNÜŞTÜRME ----------------
    def ai_ile_donustur(ham_metin):
        soru_listesi_semasi = {
            "type": "ARRAY",
            "items": {
                "type": "OBJECT",
                "properties": {
                    "soru": {"type": "STRING"},
                    "siklar": {
                        "type": "OBJECT",
                        "properties": {
                            "A": {"type": "STRING"},
                            "B": {"type": "STRING"},
                            "C": {"type": "STRING"},
                            "D": {"type": "STRING"},
                            "E": {"type": "STRING"}
                        },
                        "required": ["A", "B", "C", "D"]
                    },
                    "dogru": {"type": "STRING", "enum": ["A", "B", "C", "D", "E"]}
                },
                "required": ["soru", "siklar", "dogru"]
            }
        }

        parcalar = []
        satirlar = ham_metin.split("\n")
        mevcut_parca = []
        mevcut_uzunluk = 0
        cevap_anahtari_eki = ""
        if re.search(r'(?:Cevap\s*Anahtarı|Yanıt\s*Anahtarı)', ham_metin[-3000:], re.IGNORECASE):
            cevap_anahtari_eki = "\n\nBELGE SONU CEVAP ANAHTARI:\n" + ham_metin[-2500:]

        for satir in satirlar:
            if mevcut_uzunluk + len(satir) > 12000 and mevcut_parca:
                parcalar.append("\n".join(mevcut_parca) + cevap_anahtari_eki)
                mevcut_parca = []
                mevcut_uzunluk = 0
            mevcut_parca.append(satir)
            mevcut_uzunluk += len(satir) + 1
        if mevcut_parca:
            parcalar.append("\n".join(mevcut_parca) + (cevap_anahtari_eki if len(parcalar) > 0 else ""))

        tum_donusturulenler = []
        try:
            for idx, parca in enumerate(parcalar, start=1):
                lbl_durum.value = f"⏳ Yapay Zeka soruları ayıklıyor ({idx}/{len(parcalar)})..."
                page.update()

                prompt = (
                    "Aşağıdaki metindeki TÜM çoktan seçmeli soruları ve şıklarını (A, B, C, D, varsa E) eksiksiz çıkar. "
                    "E şıkkı yoksa boş '' bırak. Doğru şıkkı metinden bul, yoksa soruyu çözerek belirle.\n\n"
                    f"METİN:\n{parca}"
                )
                sonuc_listesi = gemini_json_cagrisi(prompt, sema=soru_listesi_semasi)
                if isinstance(sonuc_listesi, list):
                    for item in sonuc_listesi:
                        siklar_temiz = {}
                        for h in ["A", "B", "C", "D", "E"]:
                            val = str(item.get("siklar", {}).get(h, "")).strip()
                            if val:
                                siklar_temiz[h] = val
                        if item.get("soru") and len(siklar_temiz) >= 2:
                            dogru = str(item.get("dogru", "A")).strip().upper()[:1]
                            if dogru not in siklar_temiz:
                                dogru = list(siklar_temiz.keys())[0]
                            tum_donusturulenler.append({
                                "soru": str(item["soru"]).strip(),
                                "siklar": siklar_temiz,
                                "dogru": dogru
                            })

            if not tum_donusturulenler:
                raise ValueError("Geçerli soru bulunamadı.")

            state["sorular"] = tum_donusturulenler
            state["mevcut_index"] = 0
            yukleme_halkasi.visible = False
            lbl_durum.value = f"✅ {len(state['sorular'])} soru yapay zeka ile yüklendi."
            lbl_durum.color = "#27ae60"
            soruyu_ekrana_getir()
            mod_ve_sure_sec()

        except Exception as e:
            yukleme_halkasi.visible = False
            lbl_durum.value = "❌ Dönüştürme başarısız."
            lbl_durum.color = "#e74c3c"
            mesaj_goster(f"Hata: {e}", "#e74c3c")
            page.update()

    # ---------------- DOSYA SEÇİCİ (YÜKLEME & KAYDETME - FLET 1.0 ASYNC) ----------------
    async def word_yukle_tiklandi(e):
        dosyalar = await file_picker.pick_files(allowed_extensions=["docx"])
        if not dosyalar:
            return
        dosya_yolu = dosyalar[0].path
        state["sayac_aktif"] = False

        try:
            doc = docx.Document(dosya_yolu)
            tam_metin = word_metnini_oku(doc)
            if not tam_metin.strip():
                mesaj_goster("Word dosyası boş görünüyor.", "#e67e22")
                return

            yerel_sorular, eksik_var_mi, tahmini_sayi = sorulari_ayristir_gelismis(tam_metin)

            if yerel_sorular and not eksik_var_mi:
                state["sorular"] = yerel_sorular
                state["mevcut_index"] = 0
                lbl_durum.value = f"✅ {len(yerel_sorular)} soru eksiksiz yüklendi."
                lbl_durum.color = "#27ae60"
                soruyu_ekrana_getir()
                mod_ve_sure_sec()
            else:
                def ai_baslat(ev):
                    page.pop_dialog()
                    page.update()
                    if not state["client"]:
                        mesaj_goster("Önce sağ üstten Gemini API anahtarı girin.", "#e74c3c")
                        api_penceresi_ac()
                        return
                    yukleme_halkasi.visible = True
                    lbl_durum.value = "⏳ Akıllı Dönüştürücü çalışıyor..."
                    page.update()
                    threading.Thread(target=ai_ile_donustur, args=(tam_metin,), daemon=True).start()

                def yerel_kullan(ev):
                    page.pop_dialog()
                    if yerel_sorular:
                        state["sorular"] = yerel_sorular
                        state["mevcut_index"] = 0
                        lbl_durum.value = f"⚠️ Yerel olarak {len(yerel_sorular)} soru yüklendi."
                        soruyu_ekrana_getir()
                        mod_ve_sure_sec()
                    page.update()

                dlg_ai = ft.AlertDialog(
                    title=ft.Text("🤖 Farklı Format Algılandı", size=18, weight=ft.FontWeight.BOLD),
                    content=ft.Text(
                        f"Belgede yaklaşık {tahmini_sayi} soru var ancak standart ayrıştırıcı {len(yerel_sorular)} tanesini alabildi.\n\n"
                        "Yapay zeka ile tüm sorular eksiksiz ayıklansın mı?"
                    ),
                    actions=[
                        ft.TextButton("Hayır (Mevcudu Yükle)", on_click=yerel_kullan, disabled=len(yerel_sorular) == 0),
                        ft.Button("Evet, AI ile Dönüştür", bgcolor="#3498db", color="white", on_click=ai_baslat)
                    ]
                )
                page.show_dialog(dlg_ai)

        except Exception as ex:
            mesaj_goster(f"Dosya okuma hatası: {ex}", "#e74c3c")

    async def duzenli_word_kaydet(e):
        kayit_yolu = await file_picker.save_file(file_name="Duzenlenmis_Sorular.docx")
        if not kayit_yolu:
            return
        try:
            yeni_doc = docx.Document()
            for idx, s in enumerate(state["sorular"], start=1):
                yeni_doc.add_paragraph(f"{idx}. {s['soru']}")
                for h in ["A", "B", "C", "D", "E"]:
                    if h in s["siklar"]:
                        yeni_doc.add_paragraph(f"{h}) {s['siklar'][h]}")
                yeni_doc.add_paragraph(f"Cevap: {s['dogru']}\n")
            yeni_doc.save(kayit_yolu)
            mesaj_goster("Düzenli Word dosyası kaydedildi!", "#27ae60")
        except Exception as ex:
            mesaj_goster(f"Kaydetme hatası: {ex}", "#e74c3c")

    async def yanlis_word_kaydet(e):
        kayit_yolu = await file_picker.save_file(file_name="Yanlis_Sorular.docx")
        if not kayit_yolu:
            return
        try:
            doc = docx.Document()
            doc.add_heading("Yanlış Yapılan Sorular ve Hata Analizi", level=1)
            for idx, k in enumerate(state["yanlis_sorular"], start=1):
                p = doc.add_paragraph()
                p.add_run(f"{idx}. {k['soru']}").bold = True
                for h in ["A", "B", "C", "D", "E"]:
                    if h in k["siklar"]:
                        ps = doc.add_paragraph(f"   {h}) {k['siklar'][h]}")
                        if h == k["dogru"]:
                            ps.runs[0].font.color.rgb = RGBColor(39, 174, 96)
                        elif h == k["secilen"]:
                            ps.runs[0].font.color.rgb = RGBColor(192, 57, 43)
                doc.add_paragraph(f"Sizin Cevabınız: {k['secilen']} | Doğru: {k['dogru']}")
                if k.get("analiz"):
                    doc.add_paragraph(f"Analiz:\n{k['analiz']}")
                doc.add_paragraph("-" * 40)
            doc.save(kayit_yolu)
            mesaj_goster("Yanlışlar Word olarak kaydedildi!", "#27ae60")
        except Exception as ex:
            mesaj_goster(f"Kaydetme hatası: {ex}", "#e74c3c")

    # ---------------- SORU VE ŞIK EKRANI ----------------
    lbl_soru = ft.Text(
        "Başlamak için yukarıdaki klasör simgesine dokunup bir Word (.docx) dosyası seçin.",
        size=16, weight=ft.FontWeight.BOLD, color="#2c3e50"
    )

    sonuc_kutusu = ft.Container(
        visible=False,
        padding=12,
        border_radius=8,
        bgcolor="#eafaf1",
        content=ft.Text("", size=14, weight=ft.FontWeight.BOLD)
    )

    sik_butonlari = {}
    siklar_kolonu = ft.Column(spacing=10)

    def cevabi_kontrol_et(secilen_harf):
        if state["cevaplandi"] or not state["sorular"]:
            return
        state["cevaplandi"] = True

        soru_verisi = state["sorular"][state["mevcut_index"]]
        dogru_harf = soru_verisi["dogru"]

        for harf, btn in sik_butonlari.items():
            btn.disabled = True
            if harf == dogru_harf:
                btn.bgcolor = "#2ecc71"
                btn.content.color = "white"
            elif harf == secilen_harf and secilen_harf != dogru_harf:
                btn.bgcolor = "#e74c3c"
                btn.content.color = "white"

        if state["mevcut_index"] < len(state["sorular"]) - 1:
            btn_sonraki.disabled = False

        if secilen_harf == dogru_harf:
            state["dogru_sayisi"] += 1
            skor_guncelle()
            sonuc_kutusu.bgcolor = "#eafaf1"
            sonuc_kutusu.content.value = "✅ TEBRİKLER! Doğru cevap."
            sonuc_kutusu.content.color = "#1e8449"
        else:
            state["yanlis_sayisi"] += 1
            skor_guncelle()
            state["yanlis_sorular"].append({
                "soru": soru_verisi["soru"],
                "siklar": soru_verisi["siklar"],
                "secilen": secilen_harf,
                "dogru": dogru_harf,
                "analiz": ""
            })
            btn_yanlis_kaydet.disabled = False
            sonuc_kutusu.bgcolor = "#fdedec"
            sonuc_kutusu.content.value = f"❌ YANLIŞ! Doğru şık: {dogru_harf}"
            sonuc_kutusu.content.color = "#c0392b"

        sonuc_kutusu.visible = True
        page.update()

        if state["mevcut_index"] == len(state["sorular"]) - 1:
            sinavi_bitir(None)

    for harf in ["A", "B", "C", "D", "E"]:
        btn = ft.Container(
            visible=False,
            bgcolor="#ecf0f1",
            border_radius=10,
            padding=14,
            ink=True,
            on_click=lambda e, h=harf: cevabi_kontrol_et(h),
            content=ft.Text("", size=15, color="#2c3e50", weight=ft.FontWeight.W_500)
        )
        sik_butonlari[harf] = btn
        siklar_kolonu.controls.append(btn)

    def soruyu_ekrana_getir():
        state["cevaplandi"] = False
        soru_verisi = state["sorular"][state["mevcut_index"]]

        lbl_sayac.value = f"Soru: {state['mevcut_index'] + 1}/{len(state['sorular'])}"
        lbl_soru.value = soru_verisi["soru"]
        sonuc_kutusu.visible = False
        btn_sonraki.disabled = True
        btn_benzer.disabled = False

        for harf, btn in sik_butonlari.items():
            if harf in soru_verisi["siklar"]:
                btn.content.value = f"{harf}) {soru_verisi['siklar'][harf]}"
                btn.content.color = "#2c3e50"
                btn.bgcolor = "#ecf0f1"
                btn.disabled = False
                btn.visible = True
            else:
                btn.visible = False
        page.update()

    def sonraki_soru(e):
        if state["mevcut_index"] < len(state["sorular"]) - 1:
            state["mevcut_index"] += 1
            soruyu_ekrana_getir()

    # ---------------- BENZER SORU ÜRETME ----------------
    def benzer_soru_tiklandi(e):
        if not state["client"]:
            mesaj_goster("Bu özellik için Gemini API anahtarı gerekli.", "#e74c3c")
            api_penceresi_ac()
            return

        btn_benzer.disabled = True
        yukleme_halkasi.visible = True
        lbl_durum.value = "✨ Aynı konudan yeni soru hazırlanıyor..."
        page.update()

        def _uret():
            mevcut = state["sorular"][state["mevcut_index"]]
            hedef_siklar = ["A", "B", "C", "D", "E"] if len(mevcut["siklar"]) >= 5 else ["A", "B", "C", "D"]
            sema = {
                "type": "OBJECT",
                "properties": {
                    "soru": {"type": "STRING"},
                    "siklar": {
                        "type": "OBJECT",
                        "properties": {h: {"type": "STRING"} for h in hedef_siklar},
                        "required": hedef_siklar
                    },
                    "dogru": {"type": "STRING", "enum": hedef_siklar}
                },
                "required": ["soru", "siklar", "dogru"]
            }
            prompt = f"Şu soruyla aynı konuda özgün bir çoktan seçmeli soru üret:\n{mevcut['soru']}\nŞıklar: {mevcut['siklar']}"
            try:
                yeni = gemini_json_cagrisi(prompt, sema=sema)
                dogru = str(yeni.get("dogru", "A")).strip().upper()[:1]
                if dogru not in yeni["siklar"]:
                    dogru = list(yeni["siklar"].keys())[0]
                yeni["dogru"] = dogru

                state["sorular"].insert(state["mevcut_index"] + 1, yeni)
                state["mevcut_index"] += 1
                yukleme_halkasi.visible = False
                lbl_durum.value = "✨ Yeni soru eklendi!"
                skor_guncelle()
                soruyu_ekrana_getir()
            except Exception as ex:
                yukleme_halkasi.visible = False
                btn_benzer.disabled = False
                mesaj_goster(f"Soru üretilemedi: {ex}", "#e74c3c")
                page.update()

        threading.Thread(target=_uret, daemon=True).start()

    # ---------------- SINAV SONU VE TOPLU HATA ANALİZİ ----------------
    def yanlis_rapor_sayfasi_ac():
        rapor_kolonu = ft.Column(scroll=ft.ScrollMode.AUTO, expand=True, spacing=12)
        for idx, k in enumerate(state["yanlis_sorular"], start=1):
            sik_metinleri = []
            for h in ["A", "B", "C", "D", "E"]:
                if h in k["siklar"]:
                    renk = "#27ae60" if h == k["dogru"] else ("#c0392b" if h == k["secilen"] else "#2c3e50")
                    etiket = " (Doğru)" if h == k["dogru"] else (" (Senin Seçimin)" if h == k["secilen"] else "")
                    sik_metinleri.append(ft.Text(f"{h}) {k['siklar'][h]}{etiket}", color=renk, size=13))

            kart_icerik = [
                ft.Text(f"{idx}. {k['soru']}", weight=ft.FontWeight.BOLD, size=14),
                *sik_metinleri
            ]
            if k.get("analiz"):
                kart_icerik.append(ft.Container(
                    bgcolor="#f5eef8", padding=10, border_radius=6,
                    content=ft.Text(f"💡 Hata Analizi:\n{k['analiz']}", color="#6c3483", size=13)
                ))

            rapor_kolonu.controls.append(ft.Container(
                bgcolor="white", padding=14, border_radius=10,
                content=ft.Column(kart_icerik, spacing=6)
            ))

        dlg_rapor = ft.AlertDialog(
            title=ft.Text(f"📋 Yanlış Sorular ({len(state['yanlis_sorular'])})", size=18, weight=ft.FontWeight.BOLD),
            content=ft.Container(width=360, height=480, content=rapor_kolonu),
            actions=[
                ft.TextButton("Word Kaydet", on_click=yanlis_word_kaydet),
                ft.Button("Kapat", on_click=lambda _: page.pop_dialog())
            ]
        )
        page.show_dialog(dlg_rapor)

    def toplu_hata_analizi():
        yukleme_halkasi.visible = True
        lbl_durum.value = "⏳ Yapay zeka yanlışlarını analiz ediyor..."
        page.update()

        def _analiz():
            metin = ""
            for idx, k in enumerate(state["yanlis_sorular"], start=1):
                metin += f"Soru {idx}: {k['soru']}\nSeçilen: {k['secilen']}) {k['siklar'].get(k['secilen'])}\nDoğru: {k['dogru']}) {k['siklar'].get(k['dogru'])}\n\n"
            prompt = (
                "Öğrencinin yanlış yaptığı soruları analiz et. Her soru için 'soru_no' (int) ve 'analiz' (str) alanları içeren JSON listesi döndür. "
                "Nerede hata yaptığını ve doğru ipucunu 'Sen' diliyle kısa açıkla:\n\n" + metin
            )
            try:
                liste = gemini_json_cagrisi(prompt)
                for item in liste:
                    no = item.get("soru_no", 0) - 1
                    if 0 <= no < len(state["yanlis_sorular"]):
                        state["yanlis_sorular"][no]["analiz"] = item.get("analiz", "").strip()
            except Exception as ex:
                mesaj_goster(f"Analiz hatası: {ex}", "#e74c3c")
            finally:
                yukleme_halkasi.visible = False
                lbl_durum.value = "✅ Analiz tamamlandı."
                yanlis_rapor_sayfasi_ac()

        threading.Thread(target=_analiz, daemon=True).start()

    def sinavi_bitir(e):
        state["sayac_aktif"] = False
        toplam = len(state["sorular"])
        puan = round((state["dogru_sayisi"] / toplam) * 100, 1) if toplam else 0

        if not state["yanlis_sorular"]:
            mesaj_goster(f"Tebrikler! Sınav bitti. Puanınız: {puan} / 100 (Hiç yanlış yok!)", "#27ae60")
            return

        def analiz_evet(ev):
            page.pop_dialog()
            page.update()
            if not state["client"]:
                mesaj_goster("Analiz için API anahtarı gerekli.", "#e74c3c")
                api_penceresi_ac()
                return
            toplu_hata_analizi()

        def analiz_hayir(ev):
            page.pop_dialog()
            yanlis_rapor_sayfasi_ac()

        dlg_sonuc = ft.AlertDialog(
            title=ft.Text("🏁 Sınav Sonucu", size=18, weight=ft.FontWeight.BOLD),
            content=ft.Text(
                f"Toplam Soru: {toplam}\n"
                f"Doğru: {state['dogru_sayisi']}  |  Yanlış: {state['yanlis_sayisi']}\n"
                f"Puan: {puan} / 100\n\n"
                "Yapay zeka yanlış yaptığın tüm soruları analiz etsin mi?"
            ),
            actions=[
                ft.TextButton("Sadece Listele", on_click=analiz_hayir),
                ft.Button("Evet, Analiz Et", bgcolor="#9b59b6", color="white", on_click=analiz_evet)
            ]
        )
        page.show_dialog(dlg_sonuc)

    # ---------------- ÜST VE ALT ARAÇ ÇUBUKLARI ----------------
    btn_api = ft.IconButton(
        icon=ft.Icons.KEY,
        icon_color="#2ecc71" if state["api_key"] else "#e74c3c",
        tooltip="API Anahtarı",
        on_click=api_penceresi_ac
    )
    btn_duzenli_kaydet = ft.IconButton(
        icon=ft.Icons.SAVE_AS,
        icon_color="white",
        tooltip="Düzenli Word Kaydet",
        disabled=True,
        on_click=duzenli_word_kaydet
    )
    btn_yanlis_kaydet = ft.IconButton(
        icon=ft.Icons.DOWNLOAD,
        icon_color="#ff7675",
        tooltip="Yanlışları Word Kaydet",
        disabled=True,
        on_click=yanlis_word_kaydet
    )

    ust_bar = ft.Container(
        bgcolor="#2c3e50",
        padding=ft.Padding(left=12, right=8, top=10, bottom=10),
        content=ft.Row(
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
            controls=[
                ft.Row([
                    ft.IconButton(
                        icon=ft.Icons.FOLDER_OPEN,
                        icon_color="#3498db",
                        tooltip="Word Yükle",
                        on_click=word_yukle_tiklandi
                    ),
                    btn_duzenli_kaydet,
                    btn_yanlis_kaydet,
                ], spacing=0),
                ft.Row([lbl_sayac, btn_api], spacing=4)
            ]
        )
    )

    bilgi_bar = ft.Container(
        bgcolor="#34495e",
        padding=ft.Padding(left=16, right=16, top=8, bottom=8),
        content=ft.Row(
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
            controls=[lbl_skor, lbl_sure]
        )
    )

    btn_benzer = ft.Button(
        "✨ Benzer Soru",
        bgcolor="#9b59b6", color="white",
        disabled=True, on_click=benzer_soru_tiklandi
    )
    btn_sinavi_bitir = ft.Button(
        "🏁 Bitir",
        bgcolor="#e74c3c", color="white",
        disabled=True, on_click=sinavi_bitir
    )
    btn_sonraki = ft.Button(
        "Sonraki ➔",
        bgcolor="#2ecc71", color="white",
        disabled=True, on_click=sonraki_soru
    )

    alt_bar = ft.Container(
        bgcolor="white",
        padding=12,
        border=ft.Border(top=ft.BorderSide(1, "#dfe6e9")),
        content=ft.Row(
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
            controls=[btn_benzer, btn_sinavi_bitir, btn_sonraki]
        )
    )

    # Ana Sayfa Yerleşimi
    page.add(
        ust_bar,
        bilgi_bar,
        ft.Container(
            padding=ft.Padding(left=16, right=16, top=6, bottom=6),
            content=ft.Row([yukleme_halkasi, lbl_durum], spacing=8)
        ),
        ft.Container(
            expand=True,
            margin=ft.Margin(left=14, right=14, top=4, bottom=4),
            padding=18,
            bgcolor="white",
            border_radius=12,
            content=ft.Column(
                scroll=ft.ScrollMode.AUTO,
                spacing=14,
                controls=[lbl_soru, siklar_kolonu, sonuc_kutusu]
            )
        ),
        alt_bar
    )

ft.run(main)
