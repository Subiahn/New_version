"""같은 IP라도 포트(또는 TCP/UDP)가 다르면 다른 Application으로 등록할 수 있어야 한다."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from registration_rules import row_fields  # noqa: E402
from sync_planner import plan_sync  # noqa: E402

EXISTING = [
    {'ApplicationShortName': 'HTTPS', 'ApplicationType': 'Well Known Apps', 'ParentApplication': 'TCP', 'ApplicationPort': '443'},
    {'ApplicationShortName': 'web_80', 'ApplicationType': 'Server-based Apps', 'ParentApplication': 'TCP',
     'ServerAddresses': '10.0.0.20/32', 'ServerPortRange': '80'},
]


def group(name, mode, parent, ip, port=''):
    m, fields = row_fields({'ApplicationName': name, 'RegistrationType': mode, 'ParentApplication': parent,
                            'IP': ip, 'Port': port})
    return {'name': name, 'mode': m, 'fields': fields, 'rows': [2]}


def actions(groups, existing=EXISTING):
    return {p['name']: (p['action'], p['message']) for p in plan_sync(groups, existing)}


def test_same_ip_different_port_vs_existing_is_created():
    assert actions([group('api_8443', 'SBA', 'TCP', '10.0.0.20', '8443')])['api_8443'][0] == 'CREATE'


def test_same_ip_same_port_vs_existing_conflicts():
    action, message = actions([group('dup', 'SBA', 'TCP', '10.0.0.20', '80')])['dup']
    assert action == 'CONFLICT' and 'web_80 (SBA, TCP, 10.0.0.20/32, port 80)' in message


def test_overlapping_port_range_conflicts():
    assert actions([group('rng', 'SBA', 'TCP', '10.0.0.0/24', '70-90')])['rng'][0] == 'CONFLICT'


def test_same_ip_port_but_udp_is_allowed():
    assert actions([group('dns_like', 'SBA', 'UDP', '10.0.0.20', '80')])['dns_like'][0] == 'CREATE'


def test_same_file_same_ip_different_ports():
    result = actions([group('a', 'SBA', 'TCP', '10.0.0.30', '8080'), group('b', 'SBA', 'TCP', '10.0.0.30', '9090'),
                      group('c', 'SBA', 'TCP', '10.0.0.30', '9000-9100')])
    assert result['a'][0] == 'CREATE' and result['b'][0] == 'CREATE'
    assert result['c'][0] == 'CONFLICT' and 'b (SBA, TCP, 10.0.0.30/32, port 9090) in the same input file' in result['c'][1]


def test_child_uses_parent_port():
    # CHILD under HTTPS(443) on .20 does not clash with SBA .20:80, but does with SBA .20:443
    assert actions([group('ch', 'CHILD', 'HTTPS', '10.0.0.20')])['ch'][0] == 'CREATE'
    result = actions([group('s443', 'SBA', 'TCP', '10.0.0.21', '443'), group('ch2', 'CHILD', 'HTTPS', '10.0.0.21')])
    assert result['ch2'][0] == 'CONFLICT'


def test_add_port_to_existing_checks_combined_range():
    existing = EXISTING + [{'ApplicationShortName': 'api', 'ApplicationType': 'Server-based Apps', 'ParentApplication': 'TCP',
                            'ServerAddresses': '10.0.0.20/32', 'ServerPortRange': '8443'}]
    assert actions([group('api', 'SBA', 'TCP', '10.0.0.20', '8443')], existing)['api'][0] == 'MATCHED'
    assert actions([group('api', 'SBA', 'TCP', '10.0.0.20', '80')], existing)['api'][0] == 'CONFLICT'


def test_existing_name_with_other_parent_explains():
    existing = EXISTING + [{'ApplicationShortName': 'App8080', 'ApplicationType': 'Server-based Apps',
                            'ParentApplication': 'UDP', 'ServerAddresses': '10.9.9.9/32', 'ServerPortRange': '53'}]
    action, message = actions([group('app8080', 'SBA', 'TCP', '10.0.0.20', '8080')], existing)['app8080']
    assert action == 'CONFLICT'
    assert "'App8080' already exists" in message and 'ParentApplication: NETSCOUT=UDP / Excel=TCP' in message


def test_parent_case_difference_is_not_conflict():
    existing = EXISTING + [{'ApplicationShortName': 'api', 'ApplicationType': 'Server-based Apps', 'ParentApplication': 'tcp',
                            'ServerAddresses': '10.0.0.20/32', 'ServerPortRange': '8443'}]
    assert actions([group('api', 'SBA', 'TCP', '10.0.0.20', '8080')], existing)['api'][0] == 'ADD_PORT'


def test_conflict_names_app_and_range_and_related_lists_same_ip():
    existing = EXISTING + [{'ApplicationShortName': 'big_net', 'ApplicationType': 'Server-based Apps', 'ParentApplication': 'TCP',
                            'ServerAddresses': '10.0.0.0/16', 'ServerPortRange': '8080'}]
    plan = {p['name']: p for p in plan_sync([group('new8080', 'CHILD', 'HTTPS', '10.0.5.5', '8080')], existing)}
    item = plan['new8080']
    assert item['action'] == 'CONFLICT'
    assert 'big_net (SBA, TCP, 10.0.0.0/16, port 8080)' in item['message']
    plan = {p['name']: p for p in plan_sync([group('ok', 'SBA', 'TCP', '10.0.5.5', '9090')], existing)}
    assert plan['ok']['action'] == 'CREATE'
    assert plan['ok']['related'] == ['big_net (SBA, TCP, 10.0.0.0/16, port 8080)']


def test_netscout_error_text_is_extracted():
    from netscout_api import error_text, has_error
    body = (b'<?xml version="1.0"?><NG1APIErrorMessage><ErrorCode>409</ErrorCode>'
            b'<ErrorMessage>Host address 10.0.5.5 overlaps</ErrorMessage></NG1APIErrorMessage>')
    assert error_text(body) == '409 Host address 10.0.5.5 overlaps'
    assert has_error(body) and not has_error(b'<ApplicationConfigurations/>')


def test_sba_with_http_parent():
    existing = EXISTING + [{'ApplicationShortName': 'HTTP', 'ApplicationType': 'Well Known Apps', 'ParentApplication': 'TCP',
                            'ApplicationPort': '80'}]
    g = group('web_8080', 'SBA', 'HTTP', '10.0.0.20', '8080')
    assert g['fields']['ApplicationType'] == 'Server-based Apps' and g['fields']['ParentApplication'] == 'HTTP'
    action, message = actions([g], existing)['web_8080']
    assert action == 'CONFLICT' and 'getDisplayParent' in message   # not proven on this device
    proven = existing + [{'ApplicationShortName': 'old_web', 'ApplicationType': 'Server-based Apps', 'ParentApplication': 'HTTP',
                          'ServerAddresses': '10.9.9.9/32', 'ServerPortRange': '8081'}]
    assert actions([g], proven)['web_8080'][0] == 'CREATE'          # same IP as web_80, other port
    assert actions([group('web_dup', 'SBA', 'HTTP', '10.0.0.20', '80')], proven)['web_dup'][0] == 'CONFLICT'


def test_sba_http_parent_rejects_protocol():
    import pytest
    with pytest.raises(ValueError, match='Leave Protocol empty'):
        row_fields({'ApplicationName': 'x', 'RegistrationType': 'SBA', 'ParentApplication': 'HTTP',
                    'Protocol': 'TCP', 'IP': '10.1.1.1', 'Port': '8080'})


class _Resp:
    def __init__(self, status, body):
        self.status, self.body = status, body
    def read(self):
        return self.body
    def __enter__(self):
        return self
    def __exit__(self, *a):
        return False


def _client(status, body):
    from netscout_api import NetscoutClient
    c = NetscoutClient('https://ns.example:8443', 'u', 'p')
    c.opener = type('O', (), {'open': lambda self, req, timeout=30: _Resp(status, body)})()
    return c


def test_http_207_success_is_accepted():
    body = b'<Results><Result><Name>web_8080</Name><Status>201</Status><Message>Created</Message></Result></Results>'
    c = _client(207, body)
    assert c.create(b'<x/>') == body and c.last_status == 207


def test_http_207_with_failed_item_raises_with_text():
    import pytest
    body = b'<Results><Result><Status>409</Status><Message>Server address overlaps app big_net</Message></Result></Results>'
    with pytest.raises(ValueError, match='HTTP 207 - NETSCOUT: 409 Server address overlaps app big_net'):
        _client(207, body).create(b'<x/>')
