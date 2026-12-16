"""Small NETSCOUT Config API client used by registration and sync tools."""
import base64
import ssl
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET


def error_text(body, limit=600):
    """NETSCOUT 오류 응답(XML/텍스트)에서 사람이 읽을 메시지만 뽑는다."""
    try:
        root = ET.fromstring(body)
        text = ' '.join(t.strip() for t in root.itertext() if t.strip())
    except ET.ParseError:
        text = body.decode('utf-8', 'replace').strip()
    return ' '.join(text.split())[:limit]


def failed_status(body):
    """207 본문에서 항목 결과가 실패인지 (status/code 값이 2xx가 아니거나 fail·error 문구)."""
    try:
        root = ET.fromstring(body)
    except ET.ParseError:
        text = body.decode('utf-8', 'replace').lower()
        return 'fail' in text or 'error' in text
    for el in root.iter():
        tag = el.tag.split('}')[-1].lower()
        value = (el.text or '').strip()
        if tag in ('status', 'statuscode', 'code', 'httpstatus') and value.isdigit() and not value.startswith('2'):
            return True
        if tag in ('status', 'result') and value.lower() in ('failed', 'failure', 'error'):
            return True
        if 'error' in tag and value:
            return True
    return False


def has_error(body):
    """200 응답인데 본문이 오류 메시지인 경우."""
    try:
        root = ET.fromstring(body)
    except ET.ParseError:
        return False
    return any(el.tag.split('}')[-1] in ('NG1APIErrorMessage', 'ErrorCode', 'errorMessageList', 'errorCode') for el in root.iter())


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *unused):
        return None


class NetscoutClient:
    def __init__(self, base_url, username, password, ca_file=None, insecure=False, error_handler=None):
        parsed = urllib.parse.urlsplit(base_url)
        if (parsed.scheme != 'https' or not parsed.hostname or parsed.username or parsed.password
                or parsed.path not in ('', '/') or parsed.query or parsed.fragment):
            raise ValueError('--base-url must be https://host:port with no path, credentials or query')
        if ca_file and insecure:
            raise ValueError('--ca-file and --insecure cannot be used together')
        context = ssl._create_unverified_context() if insecure else ssl.create_default_context(cafile=ca_file)
        self.opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=context), NoRedirect())
        self.endpoint = base_url.rstrip('/') + '/ng1api/ncm/applications'
        self.auth = base64.b64encode(f'{username}:{password}'.encode()).decode()
        self.error_handler = error_handler
        self.last_status, self.last_body = None, b''

    def request(self, method, payload=None, application_name=None):
        url = self.endpoint
        if application_name is not None:
            url += '/' + urllib.parse.quote(application_name, safe='')
        req = urllib.request.Request(url, data=payload, method=method, headers={
            'Authorization': 'Basic ' + self.auth,
            'Accept': 'application/xml',
            'Content-Type': 'application/xml',
        })
        try:
            response = self.opener.open(req, timeout=30)
        except urllib.error.HTTPError as exc:
            detail = exc.read()
            self.last_status, self.last_body = exc.code, detail
            if self.error_handler:
                self.error_handler(exc.code, detail)
            message = error_text(detail)
            raise ValueError(f'HTTP {exc.code}' + (f' - NETSCOUT: {message}' if message else '')) from exc
        with response:
            data = response.read()
            self.last_status, self.last_body = response.status, data
            ok = {200} if method == 'GET' else {200, 201, 204, 207}
            if response.status not in ok:
                if self.error_handler:
                    self.error_handler(response.status, data)
                raise ValueError(f'Unexpected HTTP {response.status}' + (f' - NETSCOUT: {error_text(data)}' if data else ''))
            # 207(Multi-Status): 항목별 결과가 본문에 온다. 본문에 오류가 있으면 실패, 없으면 성공으로 보고
            # 다음 단계(다시 조회해 확인)에서 실제로 등록됐는지 검증한다.
            if method != 'GET' and data and (has_error(data) or (response.status == 207 and failed_status(data))):
                if self.error_handler:
                    self.error_handler(response.status, data)
                raise ValueError(f'HTTP {response.status} - NETSCOUT: ' + error_text(data))
            return data

    def get_all(self):
        return self.request('GET')

    def create(self, payload):
        return self.request('POST', payload)

    def update(self, application_name, payload):
        return self.request('PUT', payload, application_name)
