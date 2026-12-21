/**
 * NILP Mail Relay — इसे yuvak22814@gmail.com खाते में एक अलग Apps Script प्रोजेक्ट में रखें।
 * मुख्य पोर्टल स्क्रिप्ट CAI NILP के सभी ई-मेल इसी के ज़रिए भेजती है, ताकि ई-मेल
 * yuvak22814@gmail.com से जाएँ और Reply-To कार्यक्रम मेलबॉक्स (जैसे info@cai.ykvm.org) रहे।
 *
 * सेटअप:
 * 1. setup चलाएँ — यह गुप्त कुंजी KEY अपने-आप बनाकर Script properties में रखेगा (लॉग में दिखेगी)।
 *    वही कुंजी मुख्य स्क्रिप्ट में NILP_RELAY_KEY के रूप में डालें। कुंजी GitHub या चैट में न डालें।
 * 2. (वैकल्पिक) FROM = info@cai.ykvm.org — केवल तब जब Gmail में यह "Send mail as" के रूप में
 *    सत्यापित हो। तब ई-मेल उसी पते से दिखेगा।
 * 3. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone।
 *    वेब ऐप URL मुख्य स्क्रिप्ट में NILP_RELAY_URL के रूप में डालें।
 */
function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  try {
    const p = PropertiesService.getScriptProperties();
    const key = p.getProperty('KEY');
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!key || key.length < 24 || d.key !== key) return out({ ok: false, error: 'key' });
    if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(String(d.to || ''))) return out({ ok: false, error: 'to' });
    const opts = {
      name: String(d.name || 'CAI NILP 2027').slice(0, 80),
      htmlBody: String(d.htmlBody || ''),
      attachments: (d.attachments || []).slice(0, 3).map(a => Utilities.newBlob(Utilities.base64Decode(a.data), a.type, a.name))
    };
    if (d.replyTo) opts.replyTo = String(d.replyTo);
    const from = p.getProperty('FROM');
    if (from && GmailApp.getAliases().indexOf(from) >= 0) opts.from = from;
    GmailApp.sendEmail(String(d.to), String(d.subject || '').slice(0, 250), 'इस ई-मेल को HTML में देखें।', opts);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err).slice(0, 200) });
  }
}

/** एक बार चलाएँ: अनुमति देने, गुप्त कुंजी बनाने और कोटा देखने के लिए। */
function setup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('KEY')) p.setProperty('KEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''));
  Logger.log('RELAYKEY=' + p.getProperty('KEY'));
  Logger.log('आज बचा ई-मेल कोटा: ' + MailApp.getRemainingDailyQuota());
  Logger.log('Send-as पते: ' + GmailApp.getAliases().join(', '));
}
