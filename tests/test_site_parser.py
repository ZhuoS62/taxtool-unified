"""site_adapter 离线解析测试（用最小化 HTML 样本，不发网络请求）。"""
from card_audit_sync import rules
from card_audit_sync.site_adapter import _rows, _parse_batch_time, SourceUnavailable

SAMPLE = """
<html><body>
<p>最近充值导入 2026-09-09 02:54:59.730037</p>
<table id="card-audit-xbox-summary-table"><tbody>
<tr data-summary-kind="xbox" data-account="aaa@outlook.com" data-country="美国"
    data-face="1000.0000" data-rate="5.4000" data-value="5400.0000" data-count="4"><td>1</td></tr>
<tr data-summary-kind="xbox" data-account="bbb@outlook.com" data-country="巴西"
    data-face="4550.0000" data-rate="0.0000" data-value="0" data-count="21"><td>2</td></tr>
<tr data-summary-kind="xbox" data-account="ccc%40outlook.com" data-country="英国"
    data-face="abc" data-rate="6.35" data-value="10" data-count="2"><td>3</td></tr>
</tbody></table>
</body></html>
"""


def test_parse_fields_match_requirement():
    recs = _rows(SAMPLE)
    assert len(recs) == 3
    r = recs[0]
    assert r.account == "aaa@outlook.com" and r.country == "美国"
    assert r.total_face == 1000 and r.avg_rate == 5.4
    assert r.total_value == 5400 and r.txn_count == 4


def test_zero_rate_parsed_as_zero():
    recs = _rows(SAMPLE)
    assert recs[1].avg_rate == 0


def test_text_face_stays_text_for_rule_layer():
    recs = _rows(SAMPLE)
    from card_audit_sync.models import RowSnapshot
    res = rules.PlanResult()
    snap = RowSnapshot(sheet="专加", row=7, account_raw="ccc@outlook.com",
                       cells={"F": None, "G": None, "H": None, "I": None},
                       col_letters={"account": "A", "F": "F", "G": "G", "H": "H", "I": "I"})
    rules.plan_row(snap, recs[2], res)
    assert res.writes == []
    assert any(a.kind == "invalid_source_amount" for a in res.anomalies)


def test_batch_time_extracted():
    assert _parse_batch_time(SAMPLE) == "2026-09-09 02:54:59.730037"


def test_no_table_raises():
    """找不到汇总表时必须抛 SourceUnavailable，不能返回空列表冒充“无数据”。"""
    import pytest
    with pytest.raises(SourceUnavailable):
        _rows("<html><body>页面改版无此表</body></html>")
