from backend.app.services import classification_service as service


def test_category_mapping_normalizes_sku_and_uses_correct_owner_level():
    mapping = service.CategoryMapping(
        {"100274735438": service.CategoryResult("中西成药", "风湿骨科类"), "100": service.CategoryResult("保健食品", "任意")},
        {}, {"second:风湿骨科类": "药品负责人", "first:保健食品": "食品负责人"}, {},
    )
    assert mapping.lookup("1.00274735438E+11").category_owner == "药品负责人"
    assert mapping.lookup("100").category_owner == "食品负责人"
    assert mapping.lookup("").reason == "SKU编码为空"


def test_category_and_owner_conflicts_are_never_silently_selected():
    mapping = service.CategoryMapping(
        {}, {"1": [("A", "a"), ("B", "b")]}, {}, {"first:保健食品": ["甲", "乙"]},
    )
    assert mapping.lookup("1").status == "待核对"
    mapping = service.CategoryMapping({"2": service.CategoryResult("保健食品", "x")}, {}, {}, {"first:保健食品": ["甲", "乙"]})
    assert mapping.lookup("2").status == "待核对"
