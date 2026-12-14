"""Проверка правил на примерах писем: python -m unittest test_rules"""
import unittest

from livedent_mail import Mail, RuleClassifier, load_config, imap_utf7_decode, imap_utf7_encode

CFG = load_config()
CLF = RuleClassifier(CFG, own_domain="livedent.ru")


def mail(sender, subject, body="", **kw):
    return Mail(uid="1", sender=sender, sender_addr="", to="info@livedent.ru",
                subject=subject, date="", body=body, **kw)


class Rules(unittest.TestCase):
    def check(self, m, category, important=None):
        d = CLF.classify(m)
        self.assertEqual(d.category, category, d.reason)
        if important is not None:
            self.assertEqual(d.important, important)

    def test_patient(self):
        self.check(mail("Иван Петров <ivan@mail.ru>", "Хочу записаться",
                        "Здравствуйте, болит зуб, можно на завтра?"), "Пациенты", True)

    def test_patient_body_only(self):
        self.check(mail("anna@yandex.ru", "Вопрос", "Сколько стоит имплант и консультация врача?"),
                   "Пациенты", True)

    def test_booking_service_is_patient_even_if_bulk(self):
        self.check(mail("ПроДокторов <noreply@prodoctorov.ru>", "Новая запись на приём",
                        is_bulk=True, is_auto=True), "Пациенты", True)

    def test_site_form_from_own_domain(self):
        self.check(mail("noreply@livedent.ru", "Новая заявка с сайта", "Имя: Олег, хочет на приём",
                        is_auto=True), "Пациенты")

    def test_supplier(self):
        self.check(mail("sale@dentlab.ru", "Новый прайс на материалы", "Обновили цены на композит"),
                   "Поставщики", False)

    def test_accounting(self):
        self.check(mail("buh@firm.ru", "Акт сверки за ноябрь", "Просим подписать"), "Бухгалтерия")

    def test_accounting_urgent(self):
        self.check(mail("buh@firm.ru", "Срочно: счёт на оплату", ""), "Бухгалтерия", True)

    def test_contact_is_not_akt(self):
        d = CLF.classify(mail("x@y.ru", "Контакты и актуальная информация", ""))
        self.assertNotEqual(d.category, "Бухгалтерия")

    def test_bank_robot(self):
        self.check(mail("Сбербанк <noreply@sberbank.ru>", "Выписка по счёту", is_auto=True),
                   "Бухгалтерия")

    def test_newsletter(self):
        self.check(mail("Shop <news@shop.ru>", "Только сегодня скидки 50%", "акция",
                        is_bulk=True), "Рассылки", False)

    def test_spam_words(self):
        self.check(mail("guru@spam.biz", "Продвижение сайта и вывод в ТОП", "SEO недорого"), "Спам")

    def test_server_spam_flag(self):
        self.check(mail("a@b.c", "Привет", spam_flag=True), "Спам")

    def test_robot(self):
        self.check(mail("no-reply@service.ru", "Код подтверждения", "Ваш код 1234", is_auto=True),
                   "Уведомления", False)

    def test_staff(self):
        self.check(mail("Мария <maria@livedent.ru>", "Обед", "Кто идёт?"), "Сотрудники")

    def test_resume(self):
        self.check(mail("HeadHunter <noreply@hh.ru>", "Новый отклик", is_auto=True), "Сотрудники")

    def test_unknown_stays(self):
        self.check(mail("friend@mail.ru", "Привет", "Как дела?"), "Прочее", False)

    def test_unknown_urgent_flagged(self):
        self.check(mail("someone@mail.ru", "Срочно перезвоните", ""), "Прочее", True)

    def test_utf7(self):
        for name in ["Пациенты", "A&B", "Спам/Старое"]:
            self.assertEqual(imap_utf7_decode(imap_utf7_encode(name)), name)


if __name__ == "__main__":
    unittest.main()
