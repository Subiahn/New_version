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
    assert action == 'CONFLICT' and 'web_80 (port 80)' in message


def test_overlapping_port_range_conflicts():
    assert actions([group('rng', 'SBA', 'TCP', '10.0.0.0/24', '70-90')])['rng'][0] == 'CONFLICT'


def test_same_ip_port_but_udp_is_allowed():
    assert actions([group('dns_like', 'SBA', 'UDP', '10.0.0.20', '80')])['dns_like'][0] == 'CREATE'


def test_same_file_same_ip_different_ports():
    result = actions([group('a', 'SBA', 'TCP', '10.0.0.30', '8080'), group('b', 'SBA', 'TCP', '10.0.0.30', '9090'),
                      group('c', 'SBA', 'TCP', '10.0.0.30', '9000-9100')])
    assert result['a'][0] == 'CREATE' and result['b'][0] == 'CREATE'
    assert result['c'][0] == 'CONFLICT' and 'b (port 9090) in the same input file' in result['c'][1]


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
