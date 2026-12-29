"""Numune panelin uydurma melumatlari. Real sirket, adam ve ya CV yoxdur."""
import json
import os
import shutil
import tempfile
import time
import zlib
from datetime import datetime, timedelta
from pathlib import Path

# metn: (gurcu, ingilis, rus)
TERCUME = {
    "Full-stack proqramçı": ("Full-stack დეველოპერი", "Full-stack developer", "Full-stack разработчик"),
    "React proqramçı": ("React დეველოპერი", "React developer", "React-разработчик"),
    "Python proqramçı": ("Python დეველოპერი", "Python developer", "Python-разработчик"),
    "Veb proqramçı": ("ვებ დეველოპერი", "Web developer", "Веб-разработчик"),
    "QA mühəndis": ("QA ინჟინერი", "QA engineer", "QA-инженер"),
    "IT dəstək mütəxəssisi": ("IT მხარდაჭერის სპეციალისტი", "IT support specialist", "Специалист IT-поддержки"),
    "Python və React təcrübəniz əsas tələblərə uyğundur": (
        "თქვენი Python-ისა და React-ის გამოცდილება მთავარ მოთხოვნებს შეესაბამება",
        "Your Python and React experience matches the main requirements", "Ваш опыт Python и React подходит под основные требования"),
    "Docker təcrübəsi": ("Docker-ის გამოცდილება", "Docker experience", "Опыт с Docker"),
    "Sizi müsahibəyə dəvət edir və portfolionuzu görmək istəyir": (
        "გიწვევთ გასაუბრებაზე და სურს თქვენი პორტფოლიოს ნახვა", "Invites you to an interview and wants to see your portfolio",
        "Приглашает на собеседование и хочет увидеть ваше портфолио"),
    "Müraciətinizi aldığını və cavab verəcəyini yazır": (
        "წერს, რომ განაცხადი მიიღო და გიპასუხებთ", "Says your application was received and they will reply", "Пишет, что отклик получен и вам ответят"),
    "ŞİRKƏT NƏ İSTƏYİR: qısa texniki söhbət və portfolionuzdan bir layihə.": (
        "რა სურს კომპანიას: მოკლე ტექნიკური საუბარი და ერთი პროექტი პორტფოლიოდან.",
        "WHAT THE COMPANY WANTS: a short technical talk and one project from your portfolio.",
        "ЧЕГО ХОЧЕТ КОМПАНИЯ: короткая техническая беседа и один проект из портфолио."),
    "Bu gün: cavab yazın və vaxtı təsdiqləyin ({1} dəqiqə).": (
        "დღეს: უპასუხეთ და დაადასტურეთ დრო ({1} წუთი).", "Today: reply and confirm the time ({1} minutes).", "Сегодня: ответьте и подтвердите время ({1} минут)."),
    "Sabah: ən yaxşı layihənizi {1} dəqiqəlik danışığa hazırlayın.": (
        "ხვალ: მოამზადეთ თქვენი საუკეთესო პროექტის {1}-წუთიანი წარდგენა.", "Tomorrow: prepare a {1}-minute talk about your best project.",
        "Завтра: подготовьте {1}-минутный рассказ о лучшем проекте."),
    "TƏKRARLA: React hooks, REST API, Git.": ("გაიმეორეთ: React hooks, REST API, Git.", "REVIEW: React hooks, REST API, Git.", "ПОВТОРИТЕ: React hooks, REST API, Git."),
}


def hazirla():
    """Bu gunun numune qovlugunu yaradir, yolunu qaytarir."""
    os.environ["TZ"] = "Asia/Tbilisi"
    if hasattr(time, "tzset"):
        time.tzset()
    imza = zlib.crc32(Path(__file__).read_bytes())
    hedef = Path(tempfile.gettempdir()) / f"agent_panel_demo_{time.strftime('%Y%m%d')}_{imza:08x}"
    if hedef.exists():
        return str(hedef)
    # Ayrica qovluqda yazilir, sonra birden yerine qoyulur: eyni anda iki neferin acmasi fayli korlamir
    QOVLUQ = Path(tempfile.mkdtemp(prefix="agent_panel_demo_"))
    indi, t = datetime.now(), time.time()
    yaz = lambda ad, x: (QOVLUQ / ad).write_text(x if isinstance(x, str) else json.dumps(x, ensure_ascii=False), encoding="utf-8")
    ats = {"bal": 86, "catisan": "Docker", "uydurma_var": False, "uydurma": ""}
    mektub = ("Hello,\n\nI am applying for this role. I build web apps with React and Python.\nMy CV is attached.\n\nBest regards,\nNino Example")

    def is_(id_, vezife, sirket, merhele="", gun=0, **k):
        v = indi - timedelta(days=gun)
        return {"id": id_, "rev": 0, "status": "gonderildi" if merhele else "gozleyir", "xeberdarliq": "", "vaxt": v.strftime("%d.%m %H:%M"),
                "cv": "# Nino Example\nTbilisi | nino@example.com\n## Skills\n- React, Python, SQL", "ats": ats, "elan": "React, Python, REST API", "link": "",
                "thread": "", "msgid": "", "qeyd": "", "esas": "", "basliq": f"{vezife}, {sirket}", "nov": "muraciet", "hesab": "nino@example.com",
                "kime": f"hr@{id_}.example", "movzu": "Application", "metn": mektub, "merhele": merhele, "gonderme": t - gun * 86400, "menbe": "sayt",
                "sirket": sirket, "sebeb": "Python və React təcrübəniz əsas tələblərə uyğundur", **k}
    musahibe = (indi + timedelta(days=2)).strftime("%Y-%m-%dT15:00")
    plan = ("ŞİRKƏT NƏ İSTƏYİR: qısa texniki söhbət və portfolionuzdan bir layihə.\nBu gün: cavab yazın və vaxtı təsdiqləyin (10 dəqiqə).\n"
            "Sabah: ən yaxşı layihənizi 5 dəqiqəlik danışığa hazırlayın.\nTƏKRARLA: React hooks, REST API, Git.")
    isler = [
        is_("d6", "Python proqramçı", "Pixel Studio", bildirildi=0, bildiris_vaxti=t + 3 * 3600),
        is_("d1", "Veb proqramçı", "Sample Bank", "musahibe", 1, paket=plan, musahibe_vaxti=musahibe,
            cavab_xulase="Sizi müsahibəyə dəvət edir və portfolionuzu görmək istəyir"),
        is_("d2", "React proqramçı", "River Tech", "cavab", 1, cavab_xulase="Müraciətinizi aldığını və cavab verəcəyini yazır"),
        is_("d3", "Full-stack proqramçı", "Summit Soft", "gonderildi"),
        is_("d4", "Python proqramçı", "Bridge Labs", "gonderildi"),
        is_("d5", "IT dəstək mütəxəssisi", "North IT", "gonderildi")]
    gonderilen = [{"id": i["id"], "vaxt": i["gonderme"], "gun": time.strftime("%Y-%m-%d", time.localtime(i["gonderme"])), "sirket": i["sirket"],
                   "vezife": i["basliq"].split(",")[0], "kime": i["kime"], "link": ""} for i in reversed(isler) if i["merhele"]]
    gonderilen = [{"id": f"k{n}", "vaxt": t - g * 86400, "gun": (indi - timedelta(days=g)).strftime("%Y-%m-%d"), "sirket": sirket_adi,
                   "vezife": "Veb proqramçı", "kime": f"hr@demo{n}.example", "link": ""} for n, (g, sirket_adi) in enumerate(zip((6, 5, 5, 4, 3, 3, 2, 2, 2), ("Green Code", "Alpha Desk", "Code Harbor", "Nova Apps",
                  "Sky Logic", "Bright Systems", "Orbit Soft", "Delta Web", "Quick Stack")), 1)] + gonderilen
    elanlar = [{"id": str(900000 + n), "basliq": a, "basliq_az": a, "sirket": c, "yer": [y], "bal": b, "email": "", "metn": "", "deqiq": True,
                "sebeb": "Python və React təcrübəniz əsas tələblərə uyğundur", "catmayan": "Docker təcrübəsi",
                "son_tarix": (indi + timedelta(days=g)).strftime("%Y-%m-%d")}
               for n, (a, c, y, b, g) in enumerate((("Full-stack proqramçı", "Blue Wave", "Distant", 91, 3), ("React proqramçı", "River Tech", "Tbilisi", 86, 6),
                                                    ("Python proqramçı", "Star Data", "Distant", 78, 9), ("QA mühəndis", "Test House", "Tbilisi", 66, 12),
                                                    ("IT dəstək mütəxəssisi", "North IT", "Tbilisi", 58, 5)))]
    saat = lambda d: (indi - timedelta(minutes=d)).strftime("%d.%m %H:%M")
    yaz("novbe.json", isler)
    yaz("yaddas.json", {
        "avto": True, "sayt_qayda": 4, "sayt_vaxt": t, "vakansiyalar": elanlar, "baxilan": ["1"], "gonderilen": gonderilen,
        "jurnal": [[saat(6), "CV göndərildi: Full-stack proqramçı, Summit Soft"], [saat(19), "CV göndərildi: Python proqramçı, Bridge Labs"],
                   [saat(47), "Şirkət cavab yazdı (Müsahibə): Veb proqramçı, Sample Bank"], [saat(80), "Hazırlandı: Python proqramçı, Pixel Studio"]],
        "xulaseler": [{"hesab": "nino@example.com", "kimden": "Sample Bank", "movzu": "Interview", "nov": "cavab",
                       "xulase": "Sizi müsahibəyə dəvət edir və portfolionuzu görmək istəyir"}]})
    yaz("profil.txt", "Nino Example\nWeb Developer, Tbilisi\nnino@example.com\nReact, Python, SQL, Git\nEnglish, Georgian")
    yaz("token_nino@example.com.json", {"scopes": ["https://www.googleapis.com/auth/gmail.readonly", "https://www.googleapis.com/auth/gmail.send"]})
    yaz("tercume.json", {d: {k: v[n] for k, v in TERCUME.items()} for n, d in enumerate(("ka", "en", "ru"))})
    try:
        QOVLUQ.rename(hedef)
    except OSError:   # basqasi evvel yazib
        shutil.rmtree(QOVLUQ, ignore_errors=True)
    return str(hedef)
