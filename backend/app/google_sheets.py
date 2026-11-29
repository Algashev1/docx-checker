"""Small Google Sheets values client used by the batch norm-control script."""

import json
import re
import urllib.error
import urllib.parse
import urllib.request


class GoogleSheetsError(Exception):
    pass


def spreadsheet_id(value):
    match = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", value or "")
    return match.group(1) if match else value


def _request(url, token, *, method="GET", data=None):
    headers = {"Authorization": f"Bearer {token}"}
    body = None
    if data is not None:
        headers["Content-Type"] = "application/json"
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
    request = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            raw = response.read()
            return json.loads(raw.decode("utf-8")) if raw else {}
    except urllib.error.HTTPError as exc:
        try:
            payload = json.loads(exc.read().decode("utf-8", "ignore"))
            message = payload.get("error", {}).get("message") or str(exc)
        except Exception:
            message = str(exc)
        raise GoogleSheetsError(message) from exc
    except urllib.error.URLError as exc:
        raise GoogleSheetsError(f"Нет связи с Google Sheets: {exc.reason}") from exc


def get_values(token, spreadsheet, cell_range):
    sid = spreadsheet_id(spreadsheet)
    url = (
        f"https://sheets.googleapis.com/v4/spreadsheets/{sid}/values/"
        f"{urllib.parse.quote(cell_range, safe='!:$')}?majorDimension=ROWS"
    )
    return _request(url, token).get("values", [])


def update_values(token, spreadsheet, cell_range, values):
    sid = spreadsheet_id(spreadsheet)
    url = (
        f"https://sheets.googleapis.com/v4/spreadsheets/{sid}/values/"
        f"{urllib.parse.quote(cell_range, safe='!:$')}?valueInputOption=USER_ENTERED"
    )
    return _request(url, token, method="PUT", data={"values": values})


def batch_update_values(token, spreadsheet, data):
    """Write several A1 ranges in one request.

    ``data`` is a list of ``{"range": "E5", "values": [["..."]]}`` items.
    """
    sid = spreadsheet_id(spreadsheet)
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{sid}/values:batchUpdate"
    return _request(
        url,
        token,
        method="POST",
        data={"valueInputOption": "USER_ENTERED", "data": data},
    )
