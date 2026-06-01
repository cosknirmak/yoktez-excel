/*
 * YÖKTEZ veri toplama — tarayıcı konsol kodu
 * ==========================================
 * Bu kod, YÖK Ulusal Tez Merkezi'nin ARAMA SONUÇ SAYFASINDA çalışır.
 * Sayfadaki tüm tezlerin künye + özet + anahtar kelime + danışman bilgisini
 * tek seferde toplayıp "tez_tam.json" olarak indirir.
 *
 * KULLANIM:
 *   1) tez.yok.gov.tr'de aramanızı yapın, sonuç listesi açık olsun (oturum açık).
 *   2) F12 -> Console sekmesi.
 *   3) Gerekirse "allow pasting" yazıp Enter (yapıştırma engelini kaldırır).
 *   4) Bu dosyanın tamamını yapıştırıp Enter'a basın.
 *   5) İşlem bitince tez_tam.json otomatik iner. Onu yoktez_to_excel.py ile işleyin.
 *
 * Not: Sonuçlar birden fazla sayfaya bölünmüşse her sayfada ayrı çalıştırın;
 *      inen dosyaları yeniden adlandırıp hepsini script'e verebilirsiniz.
 */
(async () => {
  const rd = (typeof referenceData !== "undefined") ? referenceData : {};
  const cards = [...document.querySelectorAll(".result-card")];
  if (!cards.length) {
    console.error("Sonuç kartı bulunamadı. Arama sonuç sayfasında olduğunuzdan emin olun.");
    return;
  }
  const out = [];
  for (const card of cards) {
    const idx = card.dataset.index;
    const kayitNo = card.dataset.kayitno;
    const tezNo = card.dataset.tezno;
    const meta = (rd[idx] && rd[idx].meta) ? rd[idx].meta : {};
    const tezNoText = (card.textContent.match(/Tez No:\s*(\d+)/) || [])[1] || "";
    const enEl = card.querySelector('.card-info[style*="italic"]');
    const titleEn = enEl ? enEl.textContent.trim() : "";
    const rest = card.textContent.match(/(\d{2}\.\d{2}\.\d{4}) tarihine kadar kullanımı yazar/);
    const erisim = rest ? ("Kısıtlı (" + rest[1] + " tarihine kadar)") : "Erişime açık";
    let aj = {};
    try {
      const r = await fetch("tezBilgiDetay.jsp?kayitNo=" + encodeURIComponent(kayitNo) +
                            "&tezNo=" + encodeURIComponent(tezNo),
                            { headers: { "X-Requested-With": "XMLHttpRequest" } });
      aj = await r.json();
    } catch (e) {
      aj = { error: String(e) };
    }
    out.push({
      tezNo: tezNoText,
      yazar: meta.author || "",
      yil: meta.year || "",
      tur: meta.type || "",
      dil: meta.lang || "",
      konu: meta.subject || "",
      baslikTr: meta.title || "",
      baslikEn: titleEn,
      trOzet: aj.trOzet || "",
      enOzet: aj.enOzet || "",
      anahtarKelimeTr: aj.anahtarKelimeTr || "",
      anahtarKelimeEn: aj.anahtarKelimeEn || "",
      danisman: aj.danisman || "",
      yer: aj.yer || meta.yer || "",
      erisim: erisim
    });
    console.log("OK", tezNoText);
    await new Promise(res => setTimeout(res, 300)); // sunucuyu yormamak için kısa bekleme
  }
  const blob = new Blob([JSON.stringify(out, null, 2)], { type: "application/json" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "tez_tam.json";
  document.body.appendChild(a);
  a.click();
  a.remove();
  console.log("Bitti —", out.length, "tez indirildi.");
})();
