"""Pure desired-state comparison for NETSCOUT application synchronization."""
import ipaddress

from registration_rules import networks, ports

BASE_PARENTS = {'TCP', 'UDP', 'SCTP', 'IP'}
ADDRESS_FIELD = {'SBA': 'ServerAddresses', 'CHILD': 'HostAddresses', 'URL': 'ServerAddresses'}
PORT_FIELD = {'SBA': 'ServerPortRange', 'CHILD': 'AdditionalPort', 'WKA': 'ApplicationPort'}


def _network_set(value):
    if not value:
        return set()
    return {str(ipaddress.ip_network(x.strip(), strict=False)) for x in value.split(',') if x.strip()}


def _port_set(value):
    result = set()
    if not value:
        return result
    for part in value.split(','):
        pair = part.strip().split('-')
        result.update(range(int(pair[0]), int(pair[-1]) + 1))
    return result


def _format_ports(values):
    if not values:
        return ''
    spans = []
    for value in sorted(values):
        if spans and value == spans[-1][1] + 1:
            spans[-1] = (spans[-1][0], value)
        else:
            spans.append((value, value))
    return ports(','.join(str(a) if a == b else f'{a}-{b}' for a, b in spans))


TRANSPORTS = {'TCP', 'UDP', 'SCTP'}


def _app_mode(app):
    """기존(inventory) 또는 계획 중 앱의 유형: SBA / CHILD / URL / WKA."""
    if app.get('_mode'):
        return app['_mode']
    kind = app.get('ApplicationType', '')
    if kind == 'Server-based Apps':
        return 'SBA'
    if kind == 'URL Application' or app.get('URLAddress'):
        return 'URL'
    if app.get('HostAddresses'):
        return 'CHILD'
    return 'WKA'


def _footprint(app, by_name):
    """앱이 분류하는 (주소 목록, 포트 집합 또는 None=모든 포트, 전송 프로토콜 또는 None=모두).

    - SBA: ServerAddresses × ServerPortRange (비어 있으면 모든 포트), 프로토콜은 부모(TCP/UDP/SCTP)
    - CHILD: HostAddresses × (부모 앱의 ApplicationPort + AdditionalPort). 부모 포트를 모르면 모든 포트
    - URL 등 그 밖: 주소의 모든 포트 (예전처럼 IP만 겹쳐도 충돌)
    """
    mode = _app_mode(app)
    if mode == 'SBA':
        addresses = _network_set(app.get('ServerAddresses', ''))
        port_set = _port_set(app.get('ServerPortRange', '')) or None
        parent = app.get('ParentApplication', '')
        if parent.upper() not in TRANSPORTS:  # SBA 부모가 HTTP 같은 앱이면 그 앱의 전송 프로토콜(HTTP → TCP)
            parent = by_name.get(parent.casefold(), {}).get('ParentApplication', '')
        return addresses, port_set, parent.upper() if parent.upper() in TRANSPORTS else None
    if mode == 'CHILD':
        addresses = _network_set(app.get('HostAddresses', ''))
        parent = by_name.get(app.get('ParentApplication', '').casefold(), {})
        base = _port_set(parent.get('ApplicationPort', '')) | _port_set(parent.get('AdditionalPort', ''))
        port_set = (base | _port_set(app.get('AdditionalPort', ''))) if base else None
        return addresses, port_set, None
    addresses = _network_set(app.get('ServerAddresses', '')) | _network_set(app.get('HostAddresses', ''))
    return addresses, None, None


def _overlap_owner(mine, existing, by_name, own_name=None):
    """주소·포트·프로토콜이 모두 겹치는 다른 앱 이름. IP가 같아도 포트(또는 TCP/UDP)가 다르면 겹치지 않음."""
    addresses, port_set, transport = _footprint(mine, by_name)
    if not addresses:
        return None
    for app in existing:
        if own_name and app.get('ApplicationShortName', '').casefold() == own_name.casefold():
            continue
        other_addresses, other_ports, other_transport = _footprint(app, by_name)
        if transport and other_transport and transport != other_transport:
            continue
        if port_set is not None and other_ports is not None and not (port_set & other_ports):
            continue
        for right in other_addresses:
            other = ipaddress.ip_network(right)
            for left in addresses:
                candidate = ipaddress.ip_network(left)
                if candidate.version == other.version and candidate.overlaps(other):
                    shared = sorted(port_set & other_ports) if port_set is not None and other_ports is not None else None
                    return f"{app.get('ApplicationShortName', '?')} ({_describe(app, by_name, right, shared)})"
    return None


def _describe(app, by_name, address, shared=None):
    """'Server-based Apps, 10.0.0.0/24, port 80' 같은 설명. 포트를 모르면 'all ports'."""
    _, ports_of_app, transport = _footprint(app, by_name)
    if shared:
        port_text = 'port ' + _format_ports(set(shared))
    elif ports_of_app is None:
        port_text = 'all ports'
    else:
        port_text = 'port ' + _format_ports(ports_of_app)
    mode = _app_mode(app)
    kind = {'SBA': 'SBA', 'CHILD': f"CHILD of {app.get('ParentApplication', '?')}", 'URL': 'URL'}.get(mode, mode)
    return ', '.join(x for x in (kind, transport or '', address, port_text) if x)


def address_users(mine, apps, by_name, own_name=None):
    """포트와 상관없이 주소가 겹치는 앱 목록 (참고용). 같은 IP·다른 포트로 이미 쓰는 앱을 보여준다."""
    addresses, _, _ = _footprint(mine, by_name)
    found = []
    for app in apps:
        if own_name and app.get('ApplicationShortName', '').casefold() == own_name.casefold():
            continue
        for right in sorted(_footprint(app, by_name)[0]):
            other = ipaddress.ip_network(right)
            if any(ipaddress.ip_network(left).version == other.version and ipaddress.ip_network(left).overlaps(other)
                   for left in addresses):
                found.append(f"{app.get('ApplicationShortName', '?')} ({_describe(app, by_name, right)})")
                break
    return found


def _conflict(plan, name, group, message):
    plan.append({'action': 'CONFLICT', 'name': name, 'group': group, 'message': message})


def _remember(planned, planned_urls, name, mode, desired):
    planned.append({**desired, 'ApplicationShortName': name, '_mode': mode})
    if desired.get('URLAddress'):
        planned_urls[desired['URLAddress']] = name


def plan_sync(groups, existing):
    """Return a side-effect-free plan. Updates only add addresses/ports.

    Checks (any failure makes the item CONFLICT, and --apply then writes nothing):
    - same server/host address AND overlapping port (and same TCP/UDP/SCTP) as another existing application
      (same IP with different ports is allowed: each IP:Port can belong to a different application)
    - the same overlap with another application earlier in the same file
    - parent application missing from the inventory (new applications)
    - CHILD parent that is not a Well Known App (e.g. a server-based or URL application)
    - URL already used by another application or earlier in the same file
    """
    by_name = {a['ApplicationShortName'].casefold(): a for a in existing}
    # Applications in this file that will be created or extended; later rows are checked against them.
    planned = []
    planned_urls = {}
    plan = []
    for group in groups:
        before = len(plan)
        related = _plan_one(group, by_name, existing, planned, planned_urls, plan)
        if len(plan) > before:
            plan[-1]['related'] = related
    return plan


def _plan_one(group, by_name, existing, planned, planned_urls, plan):
    name, mode, desired = group['name'], group['mode'], group['fields']
    current = by_name.get(name.casefold())
    address_key, port_key = ADDRESS_FIELD.get(mode), PORT_FIELD.get(mode)
    desired_addresses = _network_set(desired.get(address_key, '')) if address_key else set()
    mine = {**desired, '_mode': mode}
    if current is not None and address_key:
        # 기존 앱에 IP·포트를 더하는 경우: 더한 뒤의 전체 범위로 다른 앱과 비교한다
        mine[address_key] = ','.join(sorted(desired_addresses | _network_set(current.get(address_key, ''))))
        if port_key and current.get(port_key) and desired.get(port_key):
            mine[port_key] = current[port_key] + ',' + desired[port_key]
    related = address_users(mine, existing, by_name, name) + [
        x + ' [same input file]' for x in address_users(mine, planned, by_name, name)]
    owner = _overlap_owner(mine, existing, by_name, name if current else None)
    if owner:
        _conflict(plan, name, group, f'Address and port overlap application {owner}')
        return related
    owner = _overlap_owner(mine, planned, by_name, name)
    if owner:
        _conflict(plan, name, group, f'Address and port overlap application {owner} in the same input file')
        return related
    url = desired.get('URLAddress')
    if url:
        url_owner = next((a.get('ApplicationShortName', '?') for a in existing
                          if a.get('URLAddress') == url and a.get('ApplicationShortName', '').casefold() != name.casefold()),
                         None) or planned_urls.get(url)
        if url_owner and url_owner.casefold() != name.casefold():
            _conflict(plan, name, group, f'URL already used by application {url_owner}')
            return related
    if current is None:
        parent = desired.get('ParentApplication', '')
        if parent and parent.upper() not in BASE_PARENTS and parent.casefold() not in by_name:
            # Creating the parent in the same run is deliberately unsupported: register it first.
            _conflict(plan, name, group, f'Parent application not found in NETSCOUT: {parent}')
            return related
        if mode == 'SBA' and parent.upper() not in TRANSPORTS:
            # 장비 확인: SBA + HTTP 부모를 POST하면 HTTP 500 (TrafficType.getDisplayParent() null).
            # 이미 그런 SBA가 NETSCOUT에 있을 때(= 그 장비에서 되는 구성)만 보낸다.
            proven = [a['ApplicationShortName'] for a in existing if a.get('ApplicationType') == 'Server-based Apps'
                      and a.get('ParentApplication', '').casefold() == parent.casefold()]
            if not proven:
                _conflict(plan, name, group,
                          f'SBA with parent {parent} is rejected by the Config API (HTTP 500 getDisplayParent null). '
                          f'Use SBA + TCP with the port, or CHILD + {parent} with the port as AdditionalPort')
                return related
        parent_type = by_name.get(parent.casefold(), {}).get('ApplicationType', '')
        if mode == 'CHILD' and parent_type and parent_type != 'Well Known Apps':
            # Config API v6.3.4: children are supported only under well-known applications.
            _conflict(plan, name, group, f'CHILD parent must be a Well Known App: {parent} is {parent_type}')
            return related
        plan.append({'action': 'CREATE', 'name': name, 'group': group, 'message': 'Application does not exist'})
        _remember(planned, planned_urls, name, mode, desired)
        return related
    incompatible = []
    for key in ('ApplicationType', 'ParentApplication'):
        # 대소문자만 다른 값(TCP/tcp)은 같은 것으로 본다
        if desired.get(key) and str(current.get(key) or '').casefold() != desired[key].casefold():
            incompatible.append(key)
    for key, value in desired.items():
        if key in {address_key, port_key, 'ApplicationShortName', 'ApplicationType', 'ParentApplication'}:
            continue
        if value and current.get(key) != value:
            incompatible.append(key)
    if incompatible:
        # 같은 이름의 앱이 NETSCOUT에 이미 있어 "추가(ADD_IP/ADD_PORT)"로 처리하려다 설정이 달라 멈춘 경우.
        # 무엇이 다른지 바로 보이게 NETSCOUT 값과 Excel 값을 함께 적는다.
        detail = '; '.join(f"{k}: NETSCOUT={current.get(k) or '(empty)'} / Excel={desired.get(k)}"
                           for k in sorted(set(incompatible)))
        plan.append({'action': 'CONFLICT', 'name': name, 'group': group,
                     'message': f"Application '{current.get('ApplicationShortName', name)}' already exists in NETSCOUT "
                                f"with different settings ({detail}). Use a new ApplicationName, "
                                'or match the existing settings to add IP/Port to it'})
        return related
    changes = {}
    labels = []
    if address_key:
        current_addresses = _network_set(current.get(address_key, ''))
        added = desired_addresses - current_addresses
        if added:
            limit = 48 if mode == 'URL' else 63 if mode == 'SBA' else 100000
            changes[address_key] = networks(','.join(sorted(current_addresses | desired_addresses)), limit, url=mode == 'URL')
            labels.append('ADD_IP')
    if port_key:
        wanted_ports = _port_set(desired.get(port_key, ''))
        current_ports = _port_set(current.get(port_key, ''))
        added_ports = wanted_ports - current_ports
        if added_ports:
            if mode == 'WKA':
                plan.append({'action': 'CONFLICT', 'name': name, 'group': group,
                             'message': 'WKA ApplicationPort cannot be merged'})
                return related
            changes[port_key] = _format_ports(current_ports | wanted_ports)
            labels.append('ADD_PORT')
    if changes:
        # A specific-application PUT must carry the complete approved desired
        # contract, not only the changed address/port. nGeniusONE v6.3.4 can
        # reject a sparse SBA payload when ApplicationType is absent. Start
        # from desired so type, parent and unchanged managed values remain
        # explicit, then overlay the additive unions calculated above.
        update_group = {'name': name, 'mode': mode,
                        'fields': {**desired, **changes}, 'rows': group['rows']}
        verify_group = {'name': name, 'mode': mode,
                        'fields': {**desired, **changes}, 'rows': group['rows']}
        plan.append({'action': '+'.join(labels), 'name': name, 'group': group,
                     'update_group': update_group, 'verify_group': verify_group,
                     'message': ', '.join(changes)})
        _remember(planned, planned_urls, name, mode, desired)
    else:
        plan.append({'action': 'MATCHED', 'name': name, 'group': group, 'message': 'Already matches'})
    return related
