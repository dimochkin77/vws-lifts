"""Talking to Moba, Salesforce and GitHub."""
import base64
import datetime as dt
import re
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape
from zoneinfo import ZoneInfo

import pandas as pd
import requests

MOBA_TZ = ZoneInfo("Europe/Madrid")


def _moba_time(text):
    try:
        t = dt.datetime.strptime((text or "").strip(), "%d/%m/%Y %H:%M:%S")
    except ValueError:
        return ""
    return t.replace(tzinfo=MOBA_TZ).astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")


def moba_bins(url, login, password):
    """Every bin in Moba with its tag, site code and type. Read only."""
    empty = 'xsi:type="urn:TArrayCadenas" soapenc:arrayType="xsd:string[]"'
    body = f"""<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
 xmlns:urn="urn:ExternasIntf-IExternas" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
 xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:soapenc="http://schemas.xmlsoap.org/soap/encoding/">
<soapenv:Header/>
<soapenv:Body><urn:GetElementos soapenv:encodingStyle="http://schemas.xmlsoap.org/soap/encoding/">
<urn:login xsi:type="xsd:string">{escape(login)}</urn:login>
<urn:password xsi:type="xsd:string">{escape(password)}</urn:password>
<urn:fechareferencia xsi:type="xsd:string"></urn:fechareferencia>
<urn:listaCategorias {empty}/><urn:listaCodigos {empty}/><urn:listaCodigosSecundarios {empty}/>
</urn:GetElementos></soapenv:Body></soapenv:Envelope>"""
    response = requests.post(url, data=body.encode("utf-8"), timeout=300, headers={
        "Content-Type": "text/xml; charset=utf-8", "Accept": "text/xml",
        "SOAPAction": '"urn:ExternasIntf-IExternas#GetElementos"'})
    if response.status_code != 200:
        why = re.search(r"<Descripcion>(.*?)</Descripcion>", response.text, re.S)
        raise RuntimeError(f"Moba refused the request: {why.group(1) if why else response.status_code}")
    rows = []
    for block in ET.fromstring(response.content).findall(".//return"):
        for e in ET.fromstring(block.text).findall("ELEMENTO"):
            value = lambda name: (e.findtext(name) or "").strip()
            rows.append({"tag": value("TRA_CODIGO").upper(), "code": value("SIT_CODIGO"),
                         "category": value("CAT_DESCRIPCION"),
                         "changed_utc": _moba_time(value("ULTIMOCAMBIO_SITIO"))})
    if not rows:
        raise RuntimeError("Moba sent no bins. Check the Moba details.")
    return pd.DataFrame(rows)


# The app runs from main, so saving to a separate branch does not refresh it.
HISTORY_BRANCH = "history"


def _ensure_branch(api, headers, default_branch):
    if requests.get(f"{api}/git/ref/heads/{HISTORY_BRANCH}", headers=headers, timeout=30).status_code == 200:
        return
    head = requests.get(f"{api}/git/ref/heads/{default_branch}", headers=headers, timeout=30)
    if head.status_code == 200:
        made = requests.post(f"{api}/git/refs", headers=headers, timeout=30,
                             json={"ref": f"refs/heads/{HISTORY_BRANCH}", "sha": head.json()["object"]["sha"]})
        if made.status_code == 201:
            return
    raise RuntimeError("Could not create the history branch. Check the token has Contents: Read and write.")


def _github(token, repo, path):
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}
    info = requests.get(f"https://api.github.com/repos/{repo}", headers=headers, timeout=30)
    if info.status_code != 200:
        raise RuntimeError("Cannot open the history repository. Check the GitHub lines in Secrets.")
    if not info.json().get("private"):
        raise RuntimeError("The history repository is public. Make it private first.")
    _ensure_branch(f"https://api.github.com/repos/{repo}", headers, info.json()["default_branch"])
    return f"https://api.github.com/repos/{repo}/contents/{path}", headers


def github_load(token, repo, path="history.csv"):
    """Returns (text, version). (None, None) when there is no history yet."""
    url, headers = _github(token, repo, path)
    ref = {"ref": HISTORY_BRANCH}
    meta = requests.get(url, params=ref, headers={**headers, "Accept": "application/vnd.github.object+json"}, timeout=60)
    if meta.status_code == 404:
        return None, None
    meta.raise_for_status()
    raw = requests.get(url, params=ref, headers={**headers, "Accept": "application/vnd.github.raw+json"}, timeout=60)
    raw.raise_for_status()
    return raw.content.decode("utf-8"), meta.json()["sha"]


def github_save(token, repo, text, version, path="history.csv"):
    url, headers = _github(token, repo, path)
    body = {"message": "Update lift history", "content": base64.b64encode(text.encode("utf-8")).decode(),
            "branch": HISTORY_BRANCH}
    if version:
        body["sha"] = version
    response = requests.put(url, headers=headers, json=body, timeout=120)
    if response.status_code not in (200, 201):
        raise RuntimeError(f"History was not saved (GitHub error {response.status_code}). "
                           "Check the token can write to the repository.")


def salesforce_weight_fields(username, password, security_token):
    """Lists Salesforce fields that look to do with weight charges. Reads no records."""
    from simple_salesforce import Salesforce

    sf = Salesforce(username=username, password=password, security_token=security_token)
    names = {o["name"] for o in sf.describe()["sobjects"]}
    wanted = {"Account", "Product2", "Supplier_Product__c", "Schedule__c", "PricebookEntry", "OrderItem"}
    wanted |= {n for n in names if re.search(r"weigh|excess|tariff", n, re.I)
               and not n.endswith(("__History", "__Share", "__Feed"))}
    rows = []
    for obj in sorted(wanted & names):
        for f in getattr(sf, obj).describe()["fields"]:
            if re.search(r"weigh|kg|kilo|excess|overage", f"{f['name']} {f['label']}", re.I):
                rows.append({"Object": obj, "Field label": f["label"], "API name": f["name"], "Type": f["type"]})
    return pd.DataFrame(rows, columns=["Object", "Field label", "API name", "Type"])
