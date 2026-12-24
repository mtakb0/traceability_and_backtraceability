"""
Izlenebilirlik / Geri Izlenebilirlik Araci - PyQt5 Arayuzu
-----------------------------------------------------------
Konsol scriptindeki (temizle.py) tum mantik birebir korunarak
checkbox + metin kutulariyla calisan bir masaustu arayuze tasindi.
Yatay/genis pencere: sol ve sag panel yan yana, alt kisimda log.
"""

import sys
import os
import re

import pandas as pd
from openpyxl.utils import column_index_from_string
from openpyxl import load_workbook
from openpyxl.styles import Alignment

from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit,
    QPushButton, QCheckBox, QFileDialog, QTableWidget, QTableWidgetItem,
    QTextEdit, QMessageBox, QComboBox, QGroupBox, QScrollArea, QHeaderView,
)
from PyQt5.QtCore import Qt


def masaustu_yolu():
    """Gercek Masaustu yolunu bulur. Windows'ta OneDrive tarafindan yonlendirilmis
    Masaustu (orn. C:/Users/ad/OneDrive/Desktop) dahil dogru sonucu verir, cunku
    bunu Windows'un kendi kayit defterinden okur - sabit 'Desktop' klasor adina
    guvenmez. Windows disinda (mac/linux) normal ev klasoru altina duser."""
    if os.name == "nt":
        try:
            import winreg
            anahtar_yolu = r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, anahtar_yolu) as anahtar:
                return winreg.QueryValueEx(anahtar, "Desktop")[0]
        except Exception:
            pass
    return os.path.join(os.path.expanduser("~"), "Desktop")


def sutun_harfinden_isim(dataframe, harf):
    """Ornek: 'D' -> dataframe.columns[3]. Sutunun gercek basligi ne olursa olsun
    harf bazli calisir, cunku Excel'deki pozisyona bakiyor, isme degil."""
    index = column_index_from_string(harf.strip().upper()) - 1
    return dataframe.columns[index]


MAKS_ZINCIR_DERINLIGI = 15
def zincir_coz(grup_adi, grup_sozlugu, kaynak_sutun_adi, ziyaret_edilen, derinlik=0):
    
    if grup_adi in ziyaret_edilen or derinlik > MAKS_ZINCIR_DERINLIGI:
        return []
    ziyaret_edilen.add(grup_adi)

    alt_df = grup_sozlugu.get(grup_adi)
    if alt_df is None:
        return []

    sonuc = []
    for _, satir in alt_df.iterrows():
        ham_deger = satir[kaynak_sutun_adi]
        deger = str(ham_deger).strip() if pd.notna(ham_deger) else ""
        if deger == "" or deger == "-":
            continue
        if '"' in deger:
            for alt_grup in re.findall(r'"([^"]+)"', deger):
                sonuc.extend(zincir_coz(alt_grup.strip(), grup_sozlugu, kaynak_sutun_adi, ziyaret_edilen, derinlik + 1))
        else:
            sonuc.append(satir)
    return sonuc


class TemizleArayuz(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Izlenebilirlik ve Geri Izlenebilirlik Araci")
        self.resize(1180, 640)
        self._arayuz_kur()

    # ------------------------------------------------------------------
    # ARAYUZ KURULUMU (YATAY / GENIS DUZEN: SOL PANEL + SAG PANEL)
    # ------------------------------------------------------------------
    def _arayuz_kur(self):
        disLayout = QVBoxLayout(self)

        # Ust kisim: sol panel + sag panel yan yana
        ustLayout = QHBoxLayout()

        solPanel = QWidget()
        solLayout = QVBoxLayout(solPanel)
        solLayout.setContentsMargins(0, 0, 0, 0)

        sagPanel = QWidget()
        sagLayout = QVBoxLayout(sagPanel)
        sagLayout.setContentsMargins(0, 0, 0, 0)

        solKaydirma = QScrollArea()
        solKaydirma.setWidgetResizable(True)
        solKaydirma.setWidget(solPanel)

        sagKaydirma = QScrollArea()
        sagKaydirma.setWidgetResizable(True)
        sagKaydirma.setWidget(sagPanel)

        ustLayout.addWidget(solKaydirma, 1)
        ustLayout.addWidget(sagKaydirma, 1)
        disLayout.addLayout(ustLayout, 3)

        # =========================================================
        # SOL PANEL: Dosya, Kaynak/Hedef, Bagli sutunlar, FFill
        # =========================================================

        # ---- Dosya secimleri ----
        dosyaKutu = QGroupBox("Dosya")
        dosyaLayout = QVBoxLayout(dosyaKutu)

        satir = QHBoxLayout()
        self.girdiYolEtiketi = QLabel("Excel dosyasi secilmedi")
        girdiButon = QPushButton("Excel Dosyasini Sec...")
        girdiButon.clicked.connect(self._girdi_sec)
        satir.addWidget(girdiButon)
        satir.addWidget(self.girdiYolEtiketi, 1)
        dosyaLayout.addLayout(satir)

        satir2 = QHBoxLayout()
        satir2.addWidget(QLabel("Sayfa:"))
        self.sayfaKutusu = QComboBox()
        satir2.addWidget(self.sayfaKutusu, 1)
        dosyaLayout.addLayout(satir2)

        satir2b = QHBoxLayout()
        satir2b.addWidget(QLabel("Basliklar kacinci satirda:"))
        self.baslikSatiriGiris = QLineEdit("1")
        self.baslikSatiriGiris.setFixedWidth(50)
        satir2b.addWidget(self.baslikSatiriGiris)
        satir2b.addStretch(1)
        dosyaLayout.addLayout(satir2b)

        satir3 = QHBoxLayout()
        satir3.addWidget(QLabel("Cikti dosya adi:"))
        self.ciktiAdiGiris = QLineEdit("temiz_veri.xlsx")
        self.ciktiAdiGiris.textChanged.connect(self._cikti_yolunu_guncelle)
        satir3.addWidget(self.ciktiAdiGiris)
        dosyaLayout.addLayout(satir3)

        satir4 = QHBoxLayout()
        klasorButon = QPushButton("Klasoru Degistir...")
        klasorButon.clicked.connect(self._cikti_klasoru_sec)
        self.ciktiYolEtiketi = QLabel()
        satir4.addWidget(klasorButon)
        satir4.addWidget(self.ciktiYolEtiketi, 1)
        dosyaLayout.addLayout(satir4)

        self.cikti_klasoru = masaustu_yolu()
        self._cikti_yolunu_guncelle()

        solLayout.addWidget(dosyaKutu)

        # ---- Kaynak / Hedef (zorunlu) ----
        zorunluKutu = QGroupBox("Kaynak ve Hedef Sutun (zorunlu)")
        zorunluLayout = QHBoxLayout(zorunluKutu)

        zorunluLayout.addWidget(QLabel("Kaynak (orn. E):"))
        self.kaynakGiris = QLineEdit()
        self.kaynakGiris.setFixedWidth(60)
        zorunluLayout.addWidget(self.kaynakGiris)

        zorunluLayout.addWidget(QLabel("Hedef (orn. B):"))
        self.hedefGiris = QLineEdit()
        self.hedefGiris.setFixedWidth(60)
        zorunluLayout.addWidget(self.hedefGiris)
        zorunluLayout.addStretch(1)

        solLayout.addWidget(zorunluKutu)

        # ---- Bagli sutunlar (opsiyonel) ----
        self.bagliKutu = QGroupBox("Birbirine bagli (her zaman yan yana duracak) sutun var mi?")
        self.bagliKutu.setCheckable(True)
        self.bagliKutu.setChecked(False)
        bagliLayout = QHBoxLayout(self.bagliKutu)
        bagliLayout.addWidget(QLabel("Birinci (orn. D):"))
        self.bagli1Giris = QLineEdit()
        self.bagli1Giris.setFixedWidth(60)
        bagliLayout.addWidget(self.bagli1Giris)
        bagliLayout.addWidget(QLabel("Ikinci (orn. E):"))
        self.bagli2Giris = QLineEdit()
        self.bagli2Giris.setFixedWidth(60)
        bagliLayout.addWidget(self.bagli2Giris)
        bagliLayout.addStretch(1)
        solLayout.addWidget(self.bagliKutu)

        # ---- FFill (opsiyonel) ----
        self.ffillKutu = QGroupBox("Birlestirilmis hucre iceren sutunlar var mi?")
        self.ffillKutu.setCheckable(True)
        self.ffillKutu.setChecked(False)
        ffillLayout = QHBoxLayout(self.ffillKutu)
        ffillLayout.addWidget(QLabel("Sutun harfleri (virgulle, orn. A,B,C):"))
        self.ffillGiris = QLineEdit()
        ffillLayout.addWidget(self.ffillGiris)
        solLayout.addWidget(self.ffillKutu)

        solLayout.addStretch(1)

        # =========================================================
        # SAG PANEL: Tirnakli referans, Satir silme, Sutun silme,
        #            Tekrarlayan satir, Birlestir-ortala
        # =========================================================

        # ---- Tirnakli referans (opsiyonel) ----
        self.referansKutu = QGroupBox("Tirnakli grup referansi var mi?")
        self.referansKutu.setCheckable(True)
        self.referansKutu.setChecked(False)
        referansLayout = QHBoxLayout(self.referansKutu)
        referansLayout.addWidget(QLabel("Grup/baslik sutunu (orn. A):"))
        self.grupGiris = QLineEdit()
        self.grupGiris.setFixedWidth(60)
        referansLayout.addWidget(self.grupGiris)
        referansLayout.addStretch(1)
        sagLayout.addWidget(self.referansKutu)

        # ---- Satir silme kurallari (opsiyonel) ----
        self.silmeKutu = QGroupBox("Kelime bazli satir silme kurali var mi?")
        self.silmeKutu.setCheckable(True)
        self.silmeKutu.setChecked(False)
        silmeLayout = QVBoxLayout(self.silmeKutu)

        self.silmeTablosu = QTableWidget(0, 2)
        self.silmeTablosu.setHorizontalHeaderLabels(["Sutun Harfi", "Kelime"])
        self.silmeTablosu.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.silmeTablosu.setMinimumHeight(140)
        silmeLayout.addWidget(self.silmeTablosu)

        silmeButonlar = QHBoxLayout()
        ekleBtn = QPushButton("Kural Ekle")
        ekleBtn.clicked.connect(self._silme_kural_ekle)
        silBtn = QPushButton("Secili Kurali Sil")
        silBtn.clicked.connect(self._silme_kural_sil)
        silmeButonlar.addWidget(ekleBtn)
        silmeButonlar.addWidget(silBtn)
        silmeLayout.addLayout(silmeButonlar)

        sagLayout.addWidget(self.silmeKutu)

        # ---- Silinecek sutunlar (opsiyonel) ----
        self.sutunSilKutu = QGroupBox("Ciktidan cikarilacak sutun var mi?")
        self.sutunSilKutu.setCheckable(True)
        self.sutunSilKutu.setChecked(False)
        sutunSilLayout = QHBoxLayout(self.sutunSilKutu)
        sutunSilLayout.addWidget(QLabel("Sutun harfleri (virgulle, orn. A,C):"))
        self.sutunSilGiris = QLineEdit()
        sutunSilLayout.addWidget(self.sutunSilGiris)
        sagLayout.addWidget(self.sutunSilKutu)

        # ---- Tekrarlayan satir + Birlestir ve ortala ----
        altSecenekler = QHBoxLayout()
        self.tekrarKutu = QCheckBox("Tekrarlayan satirlar temizlensin mi?")
        self.birlestirKutu = QCheckBox("Birlestirilip ortalansin mi?")
        altSecenekler.addWidget(self.tekrarKutu)
        altSecenekler.addWidget(self.birlestirKutu)
        sagLayout.addLayout(altSecenekler)

        sagLayout.addStretch(1)

        # =========================================================
        # ALT KISIM: Calistir butonu + Log alani (tam genislik)
        # =========================================================
        calistirBtn = QPushButton("CALISTIR")
        calistirBtn.setStyleSheet("font-weight: bold; padding: 8px;")
        calistirBtn.clicked.connect(self._calistir)
        disLayout.addWidget(calistirBtn)

        disLayout.addWidget(QLabel("Islem gunlugu:"))
        self.logAlani = QTextEdit()
        self.logAlani.setReadOnly(True)
        disLayout.addWidget(self.logAlani, 2)

    # ------------------------------------------------------------------
    # DOSYA SECME
    # ------------------------------------------------------------------
    def _girdi_sec(self):
        yol, _ = QFileDialog.getOpenFileName(self, "Excel Dosyasini Sec", "", "Excel Dosyalari (*.xlsx *.xls)")
        if yol:
            self.girdiYolEtiketi.setText(yol)
            try:
                wb = load_workbook(yol, read_only=True)
                self.sayfaKutusu.clear()
                self.sayfaKutusu.addItems(wb.sheetnames)
            except Exception as hata:
                QMessageBox.warning(self, "Uyari", f"Sayfa isimleri okunamadi:\n{hata}")

    def _cikti_yolunu_guncelle(self):
        dosya_adi = self.ciktiAdiGiris.text().strip() or "temiz_veri.xlsx"
        if not dosya_adi.lower().endswith(".xlsx"):
            dosya_adi += ".xlsx"
        self.ciktiYolEtiketi.setText(os.path.join(self.cikti_klasoru, dosya_adi))

    def _cikti_klasoru_sec(self):
        klasor = QFileDialog.getExistingDirectory(self, "Kayit Klasorunu Sec", self.cikti_klasoru)
        if klasor:
            self.cikti_klasoru = klasor
            self._cikti_yolunu_guncelle()

    # ------------------------------------------------------------------
    # SATIR SILME KURALLARI TABLOSU
    # ------------------------------------------------------------------
    def _silme_kural_ekle(self):
        satir = self.silmeTablosu.rowCount()
        self.silmeTablosu.insertRow(satir)
        self.silmeTablosu.setItem(satir, 0, QTableWidgetItem(""))
        self.silmeTablosu.setItem(satir, 1, QTableWidgetItem(""))

    def _silme_kural_sil(self):
        secili = self.silmeTablosu.currentRow()
        if secili >= 0:
            self.silmeTablosu.removeRow(secili)

    # ------------------------------------------------------------------
    # LOG YARDIMCISI
    # ------------------------------------------------------------------
    def _log(self, mesaj):
        self.logAlani.append(mesaj)
        QApplication.processEvents()

    # ------------------------------------------------------------------
    # ANA ISLEM (konsol scriptindeki BOLUM 2 ile birebir ayni mantik)
    # ------------------------------------------------------------------
    def _calistir(self):
        self.logAlani.clear()

        dosya_yolu = self.girdiYolEtiketi.text()
        sayfa_adi = self.sayfaKutusu.currentText()

        try:
            baslik_satiri_no = int(self.baslikSatiriGiris.text().strip())
            if baslik_satiri_no < 1:
                raise ValueError
        except ValueError:
            QMessageBox.critical(self, "Hata", "Basliklarin kacinci satirda oldugunu (1, 2, 3... gibi) gecerli bir sayi olarak gir.")
            return
        cikti_dosyasi = self.ciktiYolEtiketi.text()

        if not dosya_yolu or dosya_yolu == "Excel dosyasi secilmedi":
            QMessageBox.critical(self, "Hata", "Once bir Excel dosyasi sec.")
            return

        kaynak_sutun_harfi = self.kaynakGiris.text().strip()
        hedef_sutun_harfi = self.hedefGiris.text().strip()
        if not kaynak_sutun_harfi or not hedef_sutun_harfi:
            QMessageBox.critical(self, "Hata", "Kaynak ve hedef sutun harfleri zorunludur.")
            return

        var_mi_bagli = self.bagliKutu.isChecked()
        bagli_1 = self.bagli1Giris.text().strip()
        bagli_2 = self.bagli2Giris.text().strip()

        var_mi_ffill = self.ffillKutu.isChecked()
        doldurulacak_harfler_ham = self.ffillGiris.text().strip()

        var_mi_referans = self.referansKutu.isChecked()
        ozel_sutun = self.grupGiris.text().strip()

        var_mi_silme = self.silmeKutu.isChecked()
        silme_kurallari = []
        if var_mi_silme:
            for r in range(self.silmeTablosu.rowCount()):
                sutun_item = self.silmeTablosu.item(r, 0)
                kelime_item = self.silmeTablosu.item(r, 1)
                sutun_harfi = sutun_item.text().strip() if sutun_item else ""
                kelime = kelime_item.text().strip() if kelime_item else ""
                if sutun_harfi and kelime:
                    silme_kurallari.append((sutun_harfi, kelime))

        var_mi_sutun_silme = self.sutunSilKutu.isChecked()
        silinecek_harfler_ham = self.sutunSilGiris.text().strip()

        var_mi_tekrar_temizle = self.tekrarKutu.isChecked()
        var_mi_birlestir_ortala = self.birlestirKutu.isChecked()

        try:
            self._log("=== Islemler basliyor ===\n")

            # ---- OKUMA ----
            df = pd.read_excel(dosya_yolu, sheet_name=sayfa_adi, header=baslik_satiri_no - 1)
            self._log(f"Baslangictaki satir sayisi: {len(df)}")

            # ---- BASTAKI/SONDAKI BOSLUKLARI TEMIZLE (HER ZAMAN, OTOMATIK) ----
            for sutun in df.columns:
                df[sutun] = df[sutun].apply(lambda x: x.strip() if isinstance(x, str) else x)
            self._log("Metin hucrelerindeki bastaki/sondaki bosluklar temizlendi.")

            if var_mi_ffill and doldurulacak_harfler_ham:
                for harf in [h.strip() for h in doldurulacak_harfler_ham.split(",") if h.strip()]:
                    sutun_adi = sutun_harfinden_isim(df, harf)
                    df[sutun_adi] = df[sutun_adi].ffill()
                    self._log(f"'{harf.upper()}' sutunundaki birlestirilmis hucreler dolduruldu.")

            # ---- Sutun isimlerini sabitle ----
            kaynak_sutun_adi = sutun_harfinden_isim(df, kaynak_sutun_harfi)
            hedef_sutun_adi = sutun_harfinden_isim(df, hedef_sutun_harfi)
            bagli_1_ad = sutun_harfinden_isim(df, bagli_1) if var_mi_bagli else None
            bagli_2_ad = sutun_harfinden_isim(df, bagli_2) if var_mi_bagli else None
            grup_sutun_adi = sutun_harfinden_isim(df, ozel_sutun) if var_mi_referans else None

            silinecek_adlar = []
            if var_mi_sutun_silme and silinecek_harfler_ham:
                silinecek_adlar = [
                    sutun_harfinden_isim(df, h.strip())
                    for h in silinecek_harfler_ham.split(",") if h.strip()
                ]

            # ---- 1. ADIM: KELIME BAZLI SILME ----
            if var_mi_silme:
                for sutun_harfi, kelime in silme_kurallari:
                    sutun_adi = sutun_harfinden_isim(df, sutun_harfi)
                    onceki = len(df)
                    df = df[~df[sutun_adi].astype(str).str.upper().str.contains(kelime.upper(), na=False)]
                    self._log(f"'{sutun_harfi.upper()}' sutununda '{kelime}' gecen {onceki - len(df)} satir silindi. Kalan: {len(df)}")

            # ---- 2. ADIM: TIRNAKLI REFERANS GENISLETME (ZINCIRLEME/RECURSIVE) ----
            if var_mi_referans:
                genisletilmis_satirlar = []
                silinecek_index = []

                grup_sozlugu = {ad: g for ad, g in df.groupby(grup_sutun_adi)}

                for idx, row in df.iterrows():
                    kaynak_deger = str(row[kaynak_sutun_adi]).strip() if pd.notna(row[kaynak_sutun_adi]) else ""
                    if kaynak_deger != "-" and '"' in kaynak_deger:
                        referans_gruplar = [g.strip() for g in re.findall(r'"([^"]+)"', kaynak_deger)]
                        if referans_gruplar:
                            silinecek_index.append(idx)

                            bulunan_satirlar = []
                            for grup in referans_gruplar:
                                bulunan_satirlar.extend(
                                    zincir_coz(grup, grup_sozlugu, kaynak_sutun_adi, ziyaret_edilen=set())
                                )

                            for e_row in bulunan_satirlar:
                                yeni_satir = row.copy()
                                yeni_satir[kaynak_sutun_adi] = e_row[kaynak_sutun_adi]
                                if var_mi_bagli:
                                    yeni_satir[bagli_1_ad] = e_row[bagli_1_ad]
                                    yeni_satir[bagli_2_ad] = e_row[bagli_2_ad]
                                genisletilmis_satirlar.append(yeni_satir)

                            self._log(f"'{row[grup_sutun_adi]}' altindaki satir {referans_gruplar} basliklarina genisletildi "
                                      f"({len(bulunan_satirlar)} kayit bulundu, zincirleme dahil).")

                df = df.drop(index=silinecek_index)
                if genisletilmis_satirlar:
                    df = pd.concat([df, pd.DataFrame(genisletilmis_satirlar)], ignore_index=True)

                self._log(f"Ozel referans genisletmesi sonrasi satir sayisi: {len(df)}")

                onceki = len(df)
                df = df[df[kaynak_sutun_adi].astype(str).str.strip() != "-"]
                self._log(f"Kaynak sutunu '-' olan (cozulemeyen) {onceki - len(df)} satir silindi. Kalan: {len(df)}")

            # ---- 3. ADIM: KAYNAK SUTUNA GORE SIRALA ----
            df["_gecici_sira"] = pd.to_numeric(df[kaynak_sutun_adi], errors="coerce")
            if df["_gecici_sira"].notna().any():
                df = df.sort_values(by=["_gecici_sira", kaynak_sutun_adi])
            else:
                df = df.sort_values(by=[kaynak_sutun_adi])
            df = df.drop(columns=["_gecici_sira"])
            self._log(f"Veri '{kaynak_sutun_harfi.upper()}' (kaynak) sutununa gore siralandi.")

            # ---- 3.1 ADIM: KAYNAK SUTUN BASTA, BAGLI SUTUNLAR YAN YANA ----
            if var_mi_bagli and kaynak_sutun_adi == bagli_2_ad and kaynak_sutun_adi != bagli_1_ad:
                onde_olacaklar = [bagli_1_ad, kaynak_sutun_adi]
            else:
                onde_olacaklar = [kaynak_sutun_adi]
                if var_mi_bagli:
                    for c in (bagli_1_ad, bagli_2_ad):
                        if c not in onde_olacaklar:
                            onde_olacaklar.append(c)
            onde_olacaklar.append(hedef_sutun_adi)
            onde_olacaklar = list(dict.fromkeys(onde_olacaklar))

            diger_sutunlar = [c for c in df.columns if c not in onde_olacaklar]
            df = df[onde_olacaklar + diger_sutunlar]
            self._log(f"Sutun sirasi guncellendi: {', '.join(str(c) for c in onde_olacaklar)} en solda.")

            # ---- 4. ADIM: SUTUN SILME ----
            if var_mi_sutun_silme and silinecek_adlar:
                df = df.drop(columns=silinecek_adlar)
                self._log(f"Silinen sutunlar: {silinecek_harfler_ham}")

            # ---- 5. ADIM: TEKRARLAYAN SATIRLARI TEMIZLE ----
            if var_mi_tekrar_temizle:
                onceki = len(df)
                df = df.drop_duplicates()
                self._log(f"Birebir ayni olan {onceki - len(df)} tekrar satir silindi. Kalan: {len(df)}")

            # ---- KAYDET ----
            df.to_excel(cikti_dosyasi, sheet_name=sayfa_adi, index=False)

            # ---- 6. ADIM: BIRLESTIR VE ORTALA ----
            if var_mi_birlestir_ortala:
                self._log("Sutunlar birlestirilip ortalaniyor...")
                wb = load_workbook(cikti_dosyasi)
                ws = wb[sayfa_adi]

                def birlestir_ve_ortala(ws, sutun_no, anahtarlar, baslangic_satir=2):
                    n = len(anahtarlar)
                    i = 0
                    while i < n:
                        j = i
                        while j + 1 < n and anahtarlar[j + 1] == anahtarlar[i]:
                            j += 1
                        if j > i:
                            ws.merge_cells(
                                start_row=baslangic_satir + i, start_column=sutun_no,
                                end_row=baslangic_satir + j, end_column=sutun_no,
                            )
                        hucre = ws.cell(row=baslangic_satir + i, column=sutun_no)
                        hucre.alignment = Alignment(horizontal="center", vertical="center")
                        i = j + 1

                if var_mi_bagli and kaynak_sutun_adi in (bagli_1_ad, bagli_2_ad):
                    bagli_1_degerleri = df[bagli_1_ad].tolist()
                    bagli_2_degerleri = df[bagli_2_ad].tolist()
                    bagli_1_sutun_no = df.columns.get_loc(bagli_1_ad) + 1
                    bagli_2_sutun_no = df.columns.get_loc(bagli_2_ad) + 1
                    birlestir_ve_ortala(ws, bagli_1_sutun_no, bagli_1_degerleri)
                    birlestir_ve_ortala(ws, bagli_2_sutun_no, list(zip(bagli_1_degerleri, bagli_2_degerleri)))
                else:
                    kaynak_degerleri = df[kaynak_sutun_adi].tolist()
                    kaynak_sutun_no = df.columns.get_loc(kaynak_sutun_adi) + 1
                    birlestir_ve_ortala(ws, kaynak_sutun_no, kaynak_degerleri)

                wb.save(cikti_dosyasi)
                self._log("Birlestir ve ortala tamamlandi.")

            self._log(f"\n=== ISLEM TAMAMLANDI ===\nCikti dosyasi: {cikti_dosyasi}")
            QMessageBox.information(self, "Basarili", f"Islem tamamlandi.\n\nCikti: {cikti_dosyasi}")

        except Exception as hata:
            self._log(f"\nHATA: {hata}")
            QMessageBox.critical(self, "Hata", f"Bir hata olustu:\n{hata}")


def main():
    app = QApplication(sys.argv)
    pencere = TemizleArayuz()
    pencere.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()