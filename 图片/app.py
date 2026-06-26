from __future__ import annotations

import base64
import io
import json
import mimetypes
import os
import sys
import threading
import urllib.parse
import urllib.request
import urllib.error
import webbrowser
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as SheetImage
from PIL import Image


APP_ROOT = Path(__file__).resolve().parent
STATIC_ROOT = APP_ROOT / "static"
CONFIG_PATH = APP_ROOT / "config.json"

SKIN_WORKBOOK = Path("道具") / "T5皮肤配置表.xlsx"
TEXT_WORKBOOK = Path("文本") / "文本配置表-一般表格.xlsx"
SKIN_SHEET_NAME = "人物皮肤配置表"
CHROMA_SHEET_NAME = "时装炫彩配置表"

SKIN_ID_FIELD = "时装ID"
SKIN_NAME_ID_FIELD = "时装名称"
MALE_ICON_FIELD = "时装图标"
FEMALE_ICON_FIELD = "时装图标_女"
ITEM_ID_FIELD = "激活道具_1_道具ID"
ITEM_COUNT_FIELD = "激活道具_1_道具数量"
PRE_SKIN_FIELDS = [f"激活前置皮肤ID_{index}" for index in range(1, 6)]
TEXT_ID_FIELD = "索引ID"

FIELD_ALIASES = {
    SKIN_NAME_ID_FIELD: [
        "时装名称",
    ],
    MALE_ICON_FIELD: [
        "时装图标",
        "展示图标_男",
        "男图标",
        "男性图标",
    ],
    FEMALE_ICON_FIELD: [
        "时装图标_女",
        "展示图标_女",
        "女图标",
        "女性图标",
    ],
    TEXT_ID_FIELD: [
        "索引ID",
        "索引Id",
        "ID",
    ],
}

WEB_IMAGE_EXTENSIONS = (
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".bmp",
    ".gif",
)
IMAGE_EXTENSIONS = WEB_IMAGE_EXTENSIONS + (
    ".tga",
    ".dds",
    ".tif",
    ".tiff",
)


def read_config() -> dict:
    defaults = {
        "xlsRoot": "",
        "uiRawRoot": "",
        "feishuUrl": "https://dodjoyfs.feishu.cn/wiki/GjTBwq60liRJWBkVSNncQIpqnke?sheet=8eEqSf",
        "feishuAppId": "",
        "feishuStartRow": "2",
        "feishuEndRow": "200",
    }
    if not CONFIG_PATH.exists():
        return defaults
    try:
        data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        return {**defaults, **data}
    except json.JSONDecodeError:
        return defaults


def write_config(config: dict) -> None:
    current = read_config()
    merged = {**current, **config}
    payload = {
        "xlsRoot": str(merged.get("xlsRoot", "")).strip(),
        "uiRawRoot": str(merged.get("uiRawRoot", "")).strip(),
        "feishuUrl": str(merged.get("feishuUrl", "")).strip(),
        "feishuAppId": str(merged.get("feishuAppId", "")).strip(),
        "feishuStartRow": str(merged.get("feishuStartRow", "2")).strip(),
        "feishuEndRow": str(merged.get("feishuEndRow", "200")).strip(),
    }
    CONFIG_PATH.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def send_json(handler: SimpleHTTPRequestHandler, payload: dict, status: int = 200) -> None:
    raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(raw)))
    handler.end_headers()
    handler.wfile.write(raw)


def send_bytes(handler: SimpleHTTPRequestHandler, payload: bytes, filename: str) -> None:
    handler.send_response(200)
    handler.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    handler.send_header("Content-Disposition", f'attachment; filename="{filename}"')
    handler.send_header("Content-Length", str(len(payload)))
    handler.end_headers()
    handler.wfile.write(payload)


def read_request_json(handler: SimpleHTTPRequestHandler) -> dict:
    length = int(handler.headers.get("Content-Length", "0"))
    if length <= 0:
        return {}
    raw = handler.rfile.read(length)
    return json.loads(raw.decode("utf-8"))


def normalize_header(value: object) -> str:
    if value is None:
        return ""
    return "".join(str(value).replace("\ufeff", "").strip().split())


def field_aliases(field: str) -> list[str]:
    values = FIELD_ALIASES.get(field, [field])
    if field not in values:
        values = [field, *values]
    return values


def resolve_header_index(headers: dict[str, int], field: str) -> int | None:
    normalized_aliases = [normalize_header(alias) for alias in field_aliases(field)]
    for alias in normalized_aliases:
        if alias in headers:
            return headers[alias]

    for alias in normalized_aliases:
        for header, index in headers.items():
            if alias and (alias in header or header in alias):
                return index
    return None


def cell_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def find_header(ws, required_fields: list[str], max_scan_rows: int = 80) -> tuple[int, dict[str, int]]:
    best_headers: dict[str, int] = {}
    for row_index, row in enumerate(
        ws.iter_rows(min_row=1, max_row=min(ws.max_row, max_scan_rows), values_only=True),
        start=1,
    ):
        headers = {normalize_header(value): idx for idx, value in enumerate(row) if normalize_header(value)}
        if len(headers) > len(best_headers):
            best_headers = headers

        resolved = dict(headers)
        missing = []
        for field in required_fields:
            index = resolve_header_index(headers, field)
            if index is None:
                missing.append(field)
            else:
                resolved[normalize_header(field)] = index

        if not missing:
            return row_index, resolved

    available = "、".join(best_headers.keys()) if best_headers else "空"
    raise ValueError(f"没有找到字段: {', '.join(required_fields)}。可用字段: {available}")


def find_text_columns(text_workbook_path: Path) -> tuple[dict[str, str], dict[str, object]]:
    wb = load_workbook(text_workbook_path, read_only=True, data_only=True)
    diagnostics: dict[str, object] = {
        "sheet": "",
        "idField": TEXT_ID_FIELD,
        "nameField": "",
        "nameCandidates": [],
    }
    name_candidates = [
        "内容_简体",
        "内容简体",
        "简体内容",
        "简体中文内容",
        "文本内容",
        "文本",
        "中文",
        "简体中文",
        "简体中文文本",
        "内容",
        "显示文本",
        "名称",
        "名字",
        "value",
        "Value",
    ]

    try:
        for ws in wb.worksheets:
            try:
                header_row, headers = find_header(ws, [TEXT_ID_FIELD])
            except ValueError:
                continue

            id_col = headers[normalize_header(TEXT_ID_FIELD)]
            name_col = None
            name_field = ""
            for candidate in name_candidates:
                normalized = normalize_header(candidate)
                if normalized in headers:
                    name_col = headers[normalized]
                    name_field = candidate
                    break

            if name_col is None:
                for header, index in headers.items():
                    if index != id_col:
                        name_col = index
                        name_field = header
                        break

            if name_col is None:
                continue

            text_map: dict[str, str] = {}
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                key = cell_text(row[id_col] if id_col < len(row) else "")
                value = cell_text(row[name_col] if name_col < len(row) else "")
                if key:
                    text_map[key] = value

            diagnostics.update(
                {
                    "sheet": ws.title,
                    "nameField": name_field,
                    "rows": len(text_map),
                }
            )
            return text_map, diagnostics
    finally:
        wb.close()

    raise ValueError(f"在文本配置表中没有找到字段: {TEXT_ID_FIELD}")


def build_image_index(ui_raw_root: Path) -> dict[str, Path]:
    index: dict[str, Path] = {}
    for path in ui_raw_root.rglob("*"):
        if path.is_file() and path.suffix.lower() in IMAGE_EXTENSIONS:
            index.setdefault(path.stem.lower(), path)
            index.setdefault(path.name.lower(), path)
    return index


def find_image(icon_name: str, image_index: dict[str, Path]) -> Path | None:
    value = icon_name.strip()
    if not value:
        return None

    candidates = [value.lower(), Path(value).name.lower(), Path(value).stem.lower()]
    for candidate in candidates:
        if candidate in image_index:
            return image_index[candidate]

    for extension in IMAGE_EXTENSIONS:
        candidate = f"{Path(value).stem.lower()}{extension}"
        if candidate in image_index:
            return image_index[candidate]
    return None


def encode_path(path: Path) -> str:
    raw = str(path.resolve()).encode("utf-8")
    return base64.urlsafe_b64encode(raw).decode("ascii")


def decode_path(value: str) -> Path:
    raw = base64.urlsafe_b64decode(value.encode("ascii")).decode("utf-8")
    return Path(raw).resolve()


def is_under(path: Path, root: Path) -> bool:
    try:
        os.path.commonpath([str(path.resolve()), str(root.resolve())])
    except ValueError:
        return False
    return os.path.commonpath([str(path.resolve()), str(root.resolve())]) == str(root.resolve())


def resolve_xls_root(selected_root: Path) -> tuple[Path, list[Path]]:
    candidates = [
        selected_root,
        selected_root / "xls",
    ]
    for candidate in candidates:
        if (candidate / SKIN_WORKBOOK).exists() and (candidate / TEXT_WORKBOOK).exists():
            return candidate.resolve(), candidates
    return selected_root.resolve(), candidates


def resolve_ui_raw_root(selected_root: Path) -> tuple[Path, list[Path]]:
    candidates = [
        selected_root / "Assets" / "UIRaw",
        selected_root / "UIRaw",
        selected_root,
    ]
    for candidate in candidates:
        if candidate.exists() and candidate.is_dir():
            return candidate.resolve(), candidates
    return selected_root.resolve(), candidates


def format_tried_paths(paths: list[Path]) -> str:
    return "；".join(str(path) for path in paths)


def skin_sort_key(row: dict) -> tuple[int, int | str]:
    value = str(row.get("nameId", "")).strip()
    return (0, int(value)) if value.isdigit() else (1, value)


def row_value(row: tuple, headers: dict[str, int], field: str) -> str:
    index = headers.get(normalize_header(field))
    return cell_text(row[index] if index is not None and index < len(row) else "")


def read_skins(selected_xls_root: Path, selected_ui_raw_root: Path) -> dict:
    xls_root, xls_candidates = resolve_xls_root(selected_xls_root)
    ui_raw_root, ui_raw_candidates = resolve_ui_raw_root(selected_ui_raw_root)
    skin_workbook_path = xls_root / SKIN_WORKBOOK
    text_workbook_path = xls_root / TEXT_WORKBOOK

    if not skin_workbook_path.exists():
        raise FileNotFoundError(f"未找到皮肤配置表，已尝试: {format_tried_paths(xls_candidates)}")
    if not text_workbook_path.exists():
        raise FileNotFoundError(f"未找到文本配置表，已尝试: {format_tried_paths(xls_candidates)}")
    if not ui_raw_root.exists():
        raise FileNotFoundError(f"未找到 UIRaw 目录，已尝试: {format_tried_paths(ui_raw_candidates)}")

    text_map, text_diagnostics = find_text_columns(text_workbook_path)
    image_index = build_image_index(ui_raw_root)

    rows = []
    seen = set()
    missing_name_count = 0
    missing_image_count = 0
    header_row = 0
    parsed_sheets = []

    wb = load_workbook(skin_workbook_path, read_only=True, data_only=True)
    try:
        if SKIN_SHEET_NAME not in wb.sheetnames:
            raise ValueError(f"皮肤配置表缺少 sheet: {SKIN_SHEET_NAME}")

        for sheet_name, source_type in ((SKIN_SHEET_NAME, "人物皮肤"), (CHROMA_SHEET_NAME, "人物炫彩皮肤")):
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            header_row, headers = find_header(
                ws,
                [SKIN_NAME_ID_FIELD, MALE_ICON_FIELD, FEMALE_ICON_FIELD],
            )
            parsed_sheets.append(sheet_name)

            for row_index, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), start=header_row + 1):
                skin_id = row_value(row, headers, SKIN_ID_FIELD)
                name_id = row_value(row, headers, SKIN_NAME_ID_FIELD)
                male_icon = row_value(row, headers, MALE_ICON_FIELD)
                female_icon = row_value(row, headers, FEMALE_ICON_FIELD)
                if not name_id and not male_icon and not female_icon:
                    continue

                display_name = text_map.get(name_id, "")
                if not display_name:
                    missing_name_count += 1

                male_path = find_image(male_icon, image_index)
                female_path = find_image(female_icon, image_index)
                if male_icon and male_path is None:
                    missing_image_count += 1
                if female_icon and female_path is None:
                    missing_image_count += 1

                key = (source_type, skin_id, name_id, male_icon, female_icon)
                if key in seen:
                    continue
                seen.add(key)

                rows.append(
                    {
                        "row": row_index,
                        "sourceType": source_type,
                        "skinId": skin_id,
                        "nameId": name_id,
                        "name": display_name,
                        "itemId": row_value(row, headers, ITEM_ID_FIELD),
                        "itemCount": row_value(row, headers, ITEM_COUNT_FIELD),
                        "preSkinIds": [value for value in (row_value(row, headers, field) for field in PRE_SKIN_FIELDS) if value],
                        "maleIcon": male_icon,
                        "femaleIcon": female_icon,
                        "maleImage": image_payload(male_path, ui_raw_root) if male_path else None,
                        "femaleImage": image_payload(female_path, ui_raw_root) if female_path else None,
                    }
                )
    finally:
        wb.close()

    rows.sort(key=skin_sort_key)

    return {
        "rows": rows,
        "summary": {
            "total": len(rows),
            "missingNames": missing_name_count,
            "missingImages": missing_image_count,
            "imageFiles": len({str(path) for path in image_index.values()}),
        },
        "diagnostics": {
            "skinWorkbook": str(skin_workbook_path),
            "textWorkbook": str(text_workbook_path),
            "selectedXlsRoot": str(selected_xls_root),
            "resolvedXlsRoot": str(xls_root),
            "selectedUiRawRoot": str(selected_ui_raw_root),
            "uiRawRoot": str(ui_raw_root),
            "skinSheet": SKIN_SHEET_NAME,
            "parsedSheets": parsed_sheets,
            "skinHeaderRow": header_row,
            "text": text_diagnostics,
        },
    }


def image_payload(path: Path, ui_raw_root: Path) -> dict:
    resolved = path.resolve()
    try:
        relative = str(resolved.relative_to(ui_raw_root.resolve()))
    except ValueError:
        relative = resolved.name
    return {
        "name": resolved.name,
        "path": str(resolved),
        "relativePath": relative,
        "url": f"/api/image?path={urllib.parse.quote(encode_path(resolved))}",
    }


def image_bytes(path: Path) -> tuple[list[int], str]:
    if path.suffix.lower() in WEB_IMAGE_EXTENSIONS:
        return list(path.read_bytes()), path.name

    with Image.open(path) as image:
        output = io.BytesIO()
        image.convert("RGBA").save(output, format="PNG")
        return list(output.getvalue()), f"{path.stem}.png"


def sheet_image(path: Path, buffers: list[io.BytesIO]) -> SheetImage:
    with Image.open(path) as image:
        image = image.convert("RGBA")
        image.thumbnail((96, 96), Image.LANCZOS)
        buffer = io.BytesIO()
        image.save(buffer, format="PNG")
        buffer.seek(0)
        buffers.append(buffer)
        return SheetImage(buffer)


def export_skins_xlsx(selected_xls_root: Path, selected_ui_raw_root: Path) -> bytes:
    result = read_skins(selected_xls_root, selected_ui_raw_root)
    wb = Workbook()
    ws = wb.active
    ws.title = "人物皮肤"
    ws.append(["类型", "时装ID", "真实名称", "时装名称", "道具ID", "道具数量", "前置皮肤ID", "男图标", "男图片", "女图标", "女图片"])
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 10
    ws.column_dimensions["G"].width = 28
    ws.column_dimensions["H"].width = 28
    ws.column_dimensions["I"].width = 16
    ws.column_dimensions["J"].width = 28
    ws.column_dimensions["K"].width = 16

    buffers: list[io.BytesIO] = []
    for index, row in enumerate(result["rows"], start=2):
        ws.append([
            row.get("sourceType", ""),
            row.get("skinId", ""),
            row["name"],
            row["nameId"],
            row.get("itemId", ""),
            row.get("itemCount", ""),
            ",".join(row.get("preSkinIds", [])),
            row["maleIcon"],
            "",
            row["femaleIcon"],
            "",
        ])
        ws.row_dimensions[index].height = 78
        for column, image in (("I", row.get("maleImage")), ("K", row.get("femaleImage"))):
            if image:
                ws.add_image(sheet_image(Path(image["path"]), buffers), f"{column}{index}")
            else:
                ws[f"{column}{index}"] = "缺失"

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def normalize_match_name(value: object) -> str:
    return "".join(cell_text(value).split()).lower()


def parse_feishu_url(raw_url: str) -> dict:
    url = raw_url.strip()
    if url.startswith("ttps://"):
        url = f"h{url}"
    if not url:
        raise ValueError("请输入飞书表格链接")

    parsed = urllib.parse.urlparse(url)
    query = urllib.parse.parse_qs(parsed.query)
    sheet_id = (query.get("sheet") or query.get("gid") or [""])[0].strip()
    if not sheet_id:
        raise ValueError("飞书链接缺少 sheet 参数")

    parts = [part for part in parsed.path.split("/") if part]
    wiki_token = ""
    spreadsheet_token = ""
    for index, part in enumerate(parts):
        if part == "wiki" and index + 1 < len(parts):
            wiki_token = parts[index + 1]
        if part in {"sheets", "sheet"} and index + 1 < len(parts):
            spreadsheet_token = parts[index + 1]

    if not wiki_token and not spreadsheet_token:
        raise ValueError("无法从飞书链接解析 wiki token 或 spreadsheet token")

    return {
        "url": url,
        "sheetId": sheet_id,
        "wikiToken": wiki_token,
        "spreadsheetToken": spreadsheet_token,
    }


def feishu_json_request(method: str, url: str, payload: dict | None = None, token: str = "") -> dict:
    headers = {
        "Content-Type": "application/json; charset=utf-8",
    }
    if token:
        headers["Authorization"] = f"Bearer {token}"
    data = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
    request = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            raw = response.read().decode("utf-8")
    except urllib.error.HTTPError as exc:
        raw = exc.read().decode("utf-8", errors="replace")
        try:
            result = json.loads(raw)
            code = result.get("code", exc.code)
            msg = result.get("msg") or result.get("message") or raw[:500]
            raise RuntimeError(f"飞书接口 HTTP {exc.code}，code {code}: {msg}") from exc
        except json.JSONDecodeError:
            raise RuntimeError(f"飞书接口 HTTP {exc.code}: {raw[:500]}") from exc
    except Exception as exc:
        raise RuntimeError(f"飞书请求失败: {exc}") from exc

    try:
        result = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"飞书返回不是 JSON: {raw[:200]}") from exc

    if result.get("code", 0) != 0:
        raise RuntimeError(f"飞书接口错误 {result.get('code')}: {result.get('msg')}")
    return result


def get_feishu_token(app_id: str, app_secret: str) -> str:
    if not app_id.strip() or not app_secret.strip():
        raise ValueError("请输入飞书 app_id 和 app_secret")
    result = feishu_json_request(
        "POST",
        "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal",
        {"app_id": app_id.strip(), "app_secret": app_secret.strip()},
    )
    token = result.get("tenant_access_token") or result.get("data", {}).get("tenant_access_token")
    if not token:
        raise RuntimeError("未获取到 tenant_access_token")
    return token


def resolve_feishu_sheet(parsed_url: dict, token: str) -> tuple[str, str]:
    if parsed_url["spreadsheetToken"]:
        return parsed_url["spreadsheetToken"], parsed_url["sheetId"]

    query = urllib.parse.urlencode({"token": parsed_url["wikiToken"], "obj_type": "wiki"})
    result = feishu_json_request(
        "GET",
        f"https://open.feishu.cn/open-apis/wiki/v2/spaces/get_node?{query}",
        token=token,
    )
    node = result.get("data", {}).get("node", {})
    obj_type = node.get("obj_type", "")
    spreadsheet_token = node.get("obj_token", "")
    if obj_type not in {"sheet", "spreadsheet"} or not spreadsheet_token:
        raise RuntimeError(f"wiki 节点不是电子表格: {obj_type or '未知类型'}")
    return spreadsheet_token, parsed_url["sheetId"]


def read_feishu_column_e(spreadsheet_token: str, sheet_id: str, token: str, start_row: int, end_row: int) -> list[dict]:
    range_text = f"{sheet_id}!E{start_row}:E{end_row}"
    encoded_range = urllib.parse.quote(range_text, safe="")
    result = feishu_json_request(
        "GET",
        f"https://open.feishu.cn/open-apis/sheets/v2/spreadsheets/{spreadsheet_token}/values/{encoded_range}",
        token=token,
    )
    value_range = result.get("data", {}).get("valueRange", {})
    values = value_range.get("values") or []
    rows = []
    for offset, row in enumerate(values):
        name = cell_text(row[0] if row else "")
        rows.append({"row": start_row + offset, "name": name})
    return rows


def write_feishu_image(spreadsheet_token: str, cell_range: str, image_path: Path, token: str) -> None:
    image, name = image_bytes(image_path)
    feishu_json_request(
        "POST",
        f"https://open.feishu.cn/open-apis/sheets/v2/spreadsheets/{spreadsheet_token}/values_image",
        {
            "range": cell_range,
            "image": image,
            "name": name,
        },
        token=token,
    )


def build_skin_lookup(selected_xls_root: Path, selected_ui_raw_root: Path) -> tuple[dict[str, dict], dict]:
    result = read_skins(selected_xls_root, selected_ui_raw_root)
    lookup = {}
    for row in result["rows"]:
        key = normalize_match_name(row.get("name"))
        if key and key not in lookup:
            lookup[key] = row
    return lookup, result["summary"]


def feishu_sync(payload: dict, do_write: bool) -> dict:
    xls_root = Path(str(payload.get("xlsRoot", ""))).expanduser().resolve()
    ui_raw_root = Path(str(payload.get("uiRawRoot", ""))).expanduser().resolve()
    app_id = str(payload.get("appId", "")).strip()
    app_secret = str(payload.get("appSecret", "")).strip()
    start_row = int(str(payload.get("startRow", "2")).strip() or "2")
    end_row = int(str(payload.get("endRow", "200")).strip() or "200")
    if start_row < 1 or end_row < start_row:
        raise ValueError("飞书行号范围不正确")

    parsed_url = parse_feishu_url(str(payload.get("feishuUrl", "")))
    token = get_feishu_token(app_id, app_secret)
    spreadsheet_token, sheet_id = resolve_feishu_sheet(parsed_url, token)
    feishu_rows = read_feishu_column_e(spreadsheet_token, sheet_id, token, start_row, end_row)
    skin_lookup, skin_summary = build_skin_lookup(xls_root, ui_raw_root)

    matches = []
    missing_names = []
    missing_images = []
    written = 0
    for item in feishu_rows:
        name = item["name"]
        if not name:
            continue
        skin = skin_lookup.get(normalize_match_name(name))
        if not skin:
            missing_names.append({"row": item["row"], "name": name})
            continue

        male_image = skin.get("maleImage")
        female_image = skin.get("femaleImage")
        if not male_image or not female_image:
            missing_images.append({"row": item["row"], "name": name})
            continue

        matches.append(
            {
                "row": item["row"],
                "name": name,
                "maleIcon": skin.get("maleIcon", ""),
                "femaleIcon": skin.get("femaleIcon", ""),
            }
        )
        if do_write:
            write_feishu_image(spreadsheet_token, f"{sheet_id}!F{item['row']}:F{item['row']}", Path(male_image["path"]), token)
            write_feishu_image(spreadsheet_token, f"{sheet_id}!G{item['row']}:G{item['row']}", Path(female_image["path"]), token)
            written += 2

    write_config(
        {
            **read_config(),
            "xlsRoot": str(xls_root),
            "uiRawRoot": str(ui_raw_root),
            "feishuUrl": parsed_url["url"],
            "feishuAppId": app_id,
            "feishuStartRow": str(start_row),
            "feishuEndRow": str(end_row),
        }
    )

    return {
        "mode": "write" if do_write else "preview",
        "spreadsheetToken": spreadsheet_token,
        "sheetId": sheet_id,
        "range": f"E{start_row}:E{end_row}",
        "skinSummary": skin_summary,
        "summary": {
            "feishuRows": len([row for row in feishu_rows if row["name"]]),
            "matched": len(matches),
            "missingNames": len(missing_names),
            "missingImages": len(missing_images),
            "writtenImages": written,
        },
        "matches": matches[:100],
        "missingNames": missing_names[:100],
        "missingImages": missing_images[:100],
    }


def choose_folder(initial_dir: str = "") -> str:
    import tkinter as tk
    from tkinter import filedialog

    result = {"path": ""}

    def run_dialog() -> None:
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selected = filedialog.askdirectory(
            initialdir=initial_dir if initial_dir and Path(initial_dir).exists() else str(APP_ROOT),
            title="选择文件夹",
        )
        root.destroy()
        result["path"] = selected or ""

    thread = threading.Thread(target=run_dialog)
    thread.start()
    thread.join()
    return result["path"]


class AppHandler(SimpleHTTPRequestHandler):
    def translate_path(self, path: str) -> str:
        parsed = urllib.parse.urlparse(path)
        route = parsed.path
        if route == "/":
            return str(STATIC_ROOT / "index.html")
        candidate = (STATIC_ROOT / route.lstrip("/")).resolve()
        if not is_under(candidate, STATIC_ROOT):
            return str(STATIC_ROOT / "index.html")
        return str(candidate)

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/api/config":
            send_json(self, {"ok": True, "config": read_config()})
            return
        if parsed.path == "/api/image":
            self.serve_image(parsed)
            return
        super().do_GET()

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        try:
            if parsed.path == "/api/config":
                payload = read_request_json(self)
                write_config(payload)
                send_json(self, {"ok": True, "config": read_config()})
                return
            if parsed.path == "/api/select-folder":
                payload = read_request_json(self)
                path = choose_folder(str(payload.get("initialDir", "")))
                send_json(self, {"ok": True, "path": path})
                return
            if parsed.path == "/api/read-skins":
                payload = read_request_json(self)
                xls_root = Path(str(payload.get("xlsRoot", ""))).expanduser().resolve()
                ui_raw_root = Path(str(payload.get("uiRawRoot", ""))).expanduser().resolve()
                result = read_skins(xls_root, ui_raw_root)
                write_config({"xlsRoot": str(xls_root), "uiRawRoot": str(ui_raw_root)})
                send_json(self, {"ok": True, **result})
                return
            if parsed.path == "/api/export-skins":
                payload = read_request_json(self)
                xls_root = Path(str(payload.get("xlsRoot", ""))).expanduser().resolve()
                ui_raw_root = Path(str(payload.get("uiRawRoot", ""))).expanduser().resolve()
                send_bytes(self, export_skins_xlsx(xls_root, ui_raw_root), "skin-images.xlsx")
                return
            if parsed.path == "/api/feishu/preview":
                payload = read_request_json(self)
                result = feishu_sync(payload, do_write=False)
                send_json(self, {"ok": True, **result})
                return
            if parsed.path == "/api/feishu/import":
                payload = read_request_json(self)
                result = feishu_sync(payload, do_write=True)
                send_json(self, {"ok": True, **result})
                return
            send_json(self, {"ok": False, "error": "未知接口"}, 404)
        except Exception as exc:
            send_json(self, {"ok": False, "error": str(exc)}, 400)

    def serve_image(self, parsed: urllib.parse.ParseResult) -> None:
        params = urllib.parse.parse_qs(parsed.query)
        encoded = params.get("path", [""])[0]
        config = read_config()
        ui_raw_root = Path(config.get("uiRawRoot", "")).expanduser().resolve()
        try:
            path = decode_path(encoded)
        except Exception:
            self.send_error(400, "Bad image path")
            return

        if not path.exists() or not ui_raw_root.exists() or not is_under(path, ui_raw_root):
            self.send_error(404, "Image not found")
            return

        if path.suffix.lower() in WEB_IMAGE_EXTENSIONS:
            content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
            raw = path.read_bytes()
        else:
            try:
                with Image.open(path) as image:
                    output = io.BytesIO()
                    image.convert("RGBA").save(output, format="PNG")
                    raw = output.getvalue()
                    content_type = "image/png"
            except Exception:
                self.send_error(415, "Unsupported image format")
                return

        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)


def run() -> None:
    port = int(os.environ.get("PORT", "8765"))
    server = ThreadingHTTPServer(("127.0.0.1", port), AppHandler)
    url = f"http://127.0.0.1:{port}"
    print(f"Web UI running at {url}")
    if "--no-browser" not in sys.argv:
        webbrowser.open(url)
    server.serve_forever()


if __name__ == "__main__":
    run()
