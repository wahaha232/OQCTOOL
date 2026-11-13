"""併箱計算套用客戶名稱歸併(2026/11 介面最佳化第 2 天 D2)。"""
from datetime import datetime

from src.models.oqc_record import OQCRecord
from src.services import statistics_service
from src.utils import helpers


def _r(cust, code, sh="出口", day=13):
    return OQCRecord(date=datetime(2026, 11, day), customer=cust,
                     merged_box=code, box_count=1, shipment_type=sh)


def test_fullwidth_customer_same_code_counts_one_box():
    assert helpers.effective_box_count([_r("客戶A", "M1"), _r("客戶Ａ", "M1")]) == 1
    assert helpers.effective_box_count([_r("客戶A  ", "M1"), _r(" 客戶a", "m1")]) == 1


def test_fullwidth_code_counts_one_box():
    assert helpers.effective_box_count([_r("客戶A", "Ｍ１"), _r("客戶A", "M 1")]) == 1
    by = helpers.effective_box_count_by_shipment([_r("客戶A", "Ｍ１"), _r("客戶Ａ", "m1")])
    assert by == {"出口": 1, "國內": 0}


def test_different_customer_still_two_boxes_and_warns():
    recs = [_r("客戶A", "M1"), _r("客戶B", "M1")]
    assert helpers.effective_box_count(recs) == 2
    assert helpers.merged_box_conflict([recs[0]], recs[1]) != ""


def test_width_only_difference_no_warning():
    assert helpers.merged_box_conflict([_r("客戶A", "M1")], _r("客戶Ａ", "Ｍ1")) == ""


def test_statistics_uses_same_normalizer():
    assert statistics_service.customer_group_key is helpers.customer_group_key
