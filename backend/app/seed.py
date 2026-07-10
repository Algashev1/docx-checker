from sqlalchemy.orm import Session

from . import models

STO_RULES = [
    ("margins", "Поля страницы", "Левое поле 3 см (30 мм), правое 1.5 см (15 мм), верхнее и нижнее 2 см (20 мм)", "error"),
    ("font_name", "Гарнитура шрифта", "Шрифт должен быть Times New Roman", "error"),
    ("font_size", "Размер шрифта", "Кегль шрифта должен быть от 12 до 14 пт (высота знаков не менее 1.8 мм)", "error"),
    ("no_bold", "Полужирное начертание", "Полужирный шрифт не применяется", "warning"),
    ("alignment_justify", "Выравнивание текста", "Основной текст должен быть выровнен по ширине", "warning"),
    ("line_spacing", "Межстрочный интервал", "Межстрочный интервал должен быть полуторным (1.5)", "warning"),
    ("paragraph_indent", "Абзацный отступ", "Абзацный отступ должен быть 1.25 см", "warning"),
    ("structural_heading_format", "Оформление структурных заголовков",
     "Заголовки структурных элементов (РЕФЕРАТ, СОДЕРЖАНИЕ, ВВЕДЕНИЕ и т.д.) должны быть по центру, прописными буквами, без точки в конце, не подчёркнуты, с новой страницы", "warning"),
    ("section_heading_format", "Оформление заголовков разделов",
     "Заголовки разделов и подразделов должны начинаться с прописной буквы, без точки после номера и в конце, "
     "не подчёркнуты, с абзацным отступом (красной строкой) 1.25 см, как обычный текст", "warning"),
    ("section_new_page", "Разделы с новой страницы", "Каждый раздел должен начинаться с новой страницы", "warning"),
    ("list_item_format", "Оформление пунктов списка",
     "Ненумерованный пункт — дефис «-»; нумерованный — «1)» без точки; пункт из одного предложения, "
     "начинается с маленькой буквы (кроме имён собственных), заканчивается «;», последний пункт — «.»", "warning"),
    ("figure_caption_format", "Оформление подписей рисунков",
     "У каждой иллюстрации должна быть подпись «Рисунок N – Название» — по центру страницы, на одной странице "
     "с самим рисунком, тире «–», название с прописной буквы без точки в конце и без переноса слов; если подпись "
     "занимает несколько строк — через одинарный интервал; рисунки нумеруются по порядку (в приложениях — "
     "отдельно для каждого приложения); на каждый рисунок должна быть ссылка в тексте, расположенная раньше "
     "самого рисунка", "warning"),
    ("ai_dash_suspicion", "Подозрение на использование ИИ", "Длинное тире «—» в тексте характерно для текста, сгенерированного нейросетью", "warning"),
    ("empty_space", "Пустое пространство", "Пустые абзацы и разрывы страниц допускаются только перед началом нового раздела или структурного элемента", "warning"),
    ("page_number_footer", "Нумерация страниц", "Номера страниц должны располагаться по центру нижнего колонтитула", "warning"),
]


def seed_data(db: Session):
    sto = db.query(models.RuleSet).filter(models.RuleSet.code == "GOST_R_7_32").first()
    if sto:
        # migrate the old GOST-based ruleset in place onto the STO basis,
        # so historical check runs keep pointing at the same ruleset row
        sto.code = "STO_02068410_004"
        sto.name = "СТО 02068410-004-2018 (учебные текстовые документы)"
        sto.description = "Общие требования к учебным текстовым документам Самарского университета"
    else:
        sto = db.query(models.RuleSet).filter(models.RuleSet.code == "STO_02068410_004").first()
        if not sto:
            sto = models.RuleSet(
                code="STO_02068410_004",
                name="СТО 02068410-004-2018 (учебные текстовые документы)",
                description="Общие требования к учебным текстовым документам Самарского университета",
                is_active=True,
            )
            db.add(sto)
            db.flush()

    # drop rules that belonged to the old GOST-based set and no longer exist
    valid_codes = {code for code, *_ in STO_RULES}
    for rule in db.query(models.Rule).filter(models.Rule.rule_set_id == sto.id).all():
        if rule.code not in valid_codes:
            db.delete(rule)

    existing_codes = {r.code for r in db.query(models.Rule).filter(models.Rule.rule_set_id == sto.id).all()}
    for code, name, desc, severity in STO_RULES:
        if code not in existing_codes:
            db.add(models.Rule(
                rule_set_id=sto.id,
                code=code,
                name=name,
                description=desc,
                default_severity=severity,
                is_enabled=True,
            ))

    custom = db.query(models.RuleSet).filter(models.RuleSet.code == "CUSTOM_STO_DEMO").first()
    if not custom:
        custom = models.RuleSet(
            code="CUSTOM_STO_DEMO",
            name="Пример СТО организации (демо-заглушка)",
            description="Демонстрационный набор правил без заданных проверок — показывает, что систему можно расширять другими стандартами",
            is_active=True,
        )
        db.add(custom)

    db.commit()
