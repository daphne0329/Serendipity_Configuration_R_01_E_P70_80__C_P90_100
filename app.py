"""按固定候选Excel分配12篇新闻；不评分、不分组、不修改材料。"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
from dataclasses import dataclass
from pathlib import Path

from flask import Flask, jsonify, request
from openpyxl import load_workbook
from werkzeug.exceptions import BadRequest, HTTPException


BASE_DIR = Path(__file__).resolve().parent
TOPICS = {1: "Politics", 2: "Sports", 3: "Entertainment", 4: "Technology"}
CATEGORIES = (("Normal", "Prefer"), ("Cautious", "Cautious"), ("Exploratory", "Exploratory"))
REQUIRED_COLUMNS = (
    "Article ID", "Primary Topic", "Cross-Topic", "Title", "Article Text",
    "R_Politics", "R_Entertainment", "R_Technology", "R_Sports",
)
SELECTION_METHOD = "sha256_order_without_replacement_v1"


class MaterialError(RuntimeError):
    """材料或配置不一致时中止启动，避免用错误材料继续分配。"""


class InputError(Exception):
    def __init__(self, code: str, message: str, message_zh: str, status: int = 400):
        super().__init__(message)
        self.code, self.message, self.message_zh, self.status = code, message, message_zh, status


@dataclass(frozen=True)
class Article:
    article_id: str
    primary_topic: str
    cross_topic: str
    title: str
    text: str


@dataclass(frozen=True)
class Materials:
    deployment_id: str
    workbook_sha256: str
    pools: dict
    counts: dict


def read_object(path: Path) -> dict:
    with path.open(encoding="utf-8-sig") as handle:
        value = json.load(handle)
    if not isinstance(value, dict):
        raise MaterialError(f"配置必须是JSON对象：{path.name}")
    return value


def load_materials(base_dir: Path) -> Materials:
    config = read_object(base_dir / "config.json")
    manifest = read_object(base_dir / "manifest.json")
    deployment_id = config.get("deployment_id")
    if not isinstance(deployment_id, str) or not re.fullmatch(r"[A-Za-z0-9_\-]{1,100}", deployment_id):
        raise MaterialError("deployment_id缺失或格式无效")
    if config.get("topic_codes") != {str(k): v for k, v in TOPICS.items()}:
        raise MaterialError("主题编码必须为1政治、2体育、3娱乐、4科技")
    if config.get("return_counts") != {name: 4 for name, _ in CATEGORIES}:
        raise MaterialError("当前接口要求三类各返回4篇")
    if config.get("selection_method") != SELECTION_METHOD:
        raise MaterialError("抽取方法标识与代码不一致")
    if manifest.get("selection_method") != SELECTION_METHOD:
        raise MaterialError("manifest中的抽取方法标识与代码不一致")
    for key in ("deployment_id", "scheme", "candidate_config_id"):
        if not config.get(key) or config.get(key) != manifest.get(key):
            raise MaterialError(f"配置与manifest不一致：{key}")
    if config.get("offline_selection") != manifest.get("offline_selection"):
        raise MaterialError("离线参数记录与manifest不一致")
    filename = config.get("pool_file")
    if not isinstance(filename, str) or not filename or any(c in filename for c in "/\\:"):
        raise MaterialError("pool_file必须是部署包内的Excel文件名")
    if filename != manifest.get("workbook_filename"):
        raise MaterialError("Excel文件名与manifest不一致")
    workbook_path = base_dir / filename
    actual_sha = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    if actual_sha != manifest.get("workbook_sha256"):
        raise MaterialError("Excel校验值与manifest不一致；请核查材料，不可静默替换")

    pools, counts, seen_ids = {}, {}, set()
    workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    try:
        expected_sheets = [name for name, _ in CATEGORIES]
        if set(workbook.sheetnames) != set(expected_sheets):
            raise MaterialError("工作表必须为Normal、Cautious、Exploratory")
        if workbook.sheetnames != manifest.get("sheets"):
            raise MaterialError("工作表名称／顺序与manifest不一致")
        for sheet_name, _ in CATEGORIES:
            sheet = workbook[sheet_name]
            rows = sheet.iter_rows(values_only=True)
            columns = list(next(rows, ()))
            if len(set(columns)) != len(columns) or not all(isinstance(c, str) for c in columns):
                raise MaterialError(f"{sheet_name}列名存在空值或重复")
            if not set(REQUIRED_COLUMNS).issubset(columns):
                raise MaterialError(f"{sheet_name}缺少必要列：{sorted(set(REQUIRED_COLUMNS) - set(columns))}")
            if columns != manifest.get("columns", {}).get(sheet_name):
                raise MaterialError(f"{sheet_name}列名／顺序与manifest不一致")
            counts[sheet_name] = 0
            for row_number, values in enumerate(rows, 2):
                if all(value is None for value in values):
                    continue
                row = dict(zip(columns, values))
                for column in ("Article ID", "Primary Topic", "Title", "Article Text"):
                    value = row[column]
                    if not isinstance(value, str) or not value.strip() or value.startswith("="):
                        raise MaterialError(f"{sheet_name}第{row_number}行的{column}无效")
                article_id = row["Article ID"]
                if article_id != article_id.strip() or article_id in seen_ids:
                    raise MaterialError(f"文章编号重复或带首尾空格：{article_id}")
                seen_ids.add(article_id)
                primary = row["Primary Topic"]
                cross = row["Cross-Topic"]
                if cross is None or (isinstance(cross, str) and not cross.strip()):
                    cross = ""
                if primary not in TOPICS.values():
                    raise MaterialError(f"{sheet_name}第{row_number}行主主题拼写无效")
                if sheet_name == "Normal":
                    if cross != "":
                        raise MaterialError("Normal中存在跨主题文章")
                    key = (sheet_name, primary, "")
                else:
                    if cross not in TOPICS.values() or cross == primary:
                        raise MaterialError(f"{sheet_name}存在无效的主主题／跨主题组合")
                    key = (sheet_name, cross, primary)
                for column in REQUIRED_COLUMNS[5:]:
                    value = row[column]
                    if type(value) not in (int, float) or not math.isfinite(value) or not -1 <= value <= 1:
                        raise MaterialError(f"{sheet_name}第{row_number}行的{column}无效")
                pools.setdefault(key, []).append(Article(article_id, primary, cross, row["Title"], row["Article Text"]))
                counts[sheet_name] += 1
    finally:
        workbook.close()

    if counts != manifest.get("counts"):
        raise MaterialError("工作表文章数量与manifest不一致")
    for preferred in TOPICS.values():
        if len(pools.get(("Normal", preferred, ""), ())) < 4:
            raise MaterialError(f"{preferred}常规池不足4篇")
        for rarely_read in TOPICS.values():
            if preferred == rarely_read:
                continue
            for sheet_name in ("Cautious", "Exploratory"):
                if len(pools.get((sheet_name, preferred, rarely_read), ())) < 4:
                    raise MaterialError(f"{sheet_name}中A={preferred}、B={rarely_read}不足4篇")
    return Materials(deployment_id, actual_sha, {key: tuple(value) for key, value in pools.items()}, counts)


def parse_topic(value, field: str) -> int:
    if isinstance(value, str):
        value = value.strip()
        if "${" in value or "{{" in value:
            raise InputError("UNRESOLVED_REFERENCE", f"{field} contains unresolved piped text.", f"{field}中的题目引用尚未解析。")
        if re.fullmatch(r"[1-4]", value):
            return int(value)
    elif type(value) is int and value in TOPICS:
        return value
    elif type(value) is float and math.isfinite(value) and value.is_integer() and value in TOPICS:
        return int(value)
    raise InputError("INVALID_TOPIC_CODE", f"{field} must be a whole-number topic code from 1 to 4.", f"{field}必须是1至4的整数主题编码，可使用相应数字字符串。")


def parse_request(data) -> tuple[int, int, str]:
    if not isinstance(data, dict):
        raise InputError("INVALID_JSON_OBJECT", "The JSON body must be an object.", "JSON请求体必须是对象。")
    if "non_preferred" in data:
        raise InputError("LEGACY_PARAMETER", "Use rarely_read instead of non_preferred.", "请将旧参数non_preferred改为rarely_read。")
    required = {"preferred", "rarely_read", "participant_id"}
    missing = required - data.keys()
    if missing:
        names = ", ".join(sorted(missing))
        raise InputError("MISSING_PARAMETER", f"Missing parameter(s): {names}.", f"缺少参数：{names}。")
    if set(data) - required:
        raise InputError("UNEXPECTED_PARAMETER", "Only preferred, rarely_read and participant_id are accepted.", "仅接受preferred、rarely_read和participant_id三个参数。")
    preferred = parse_topic(data["preferred"], "preferred")
    rarely_read = parse_topic(data["rarely_read"], "rarely_read")
    if preferred == rarely_read:
        raise InputError("SAME_TOPICS", "preferred and rarely_read must be different.", "最喜欢主题与很少阅读主题必须不同。")
    participant_id = data["participant_id"]
    if not isinstance(participant_id, str):
        raise InputError("INVALID_PARTICIPANT_ID", "participant_id must be a non-empty text identifier.", "participant_id必须是非空文字编号。")
    participant_id = participant_id.strip()
    if not re.fullmatch(r"[A-Za-z0-9._:\-]{1,128}", participant_id):
        raise InputError("INVALID_PARTICIPANT_ID", "participant_id must contain 1-128 letters, digits, underscores, dots, colons or hyphens.", "participant_id须为1—128位字母、数字、下划线、点、冒号或连字符；请检查是否仍是未解析引用。")
    return preferred, rarely_read, participant_id


def assign_articles(materials: Materials, preferred_code: int, rarely_read_code: int, participant_id: str) -> dict:
    preferred, rarely_read = TOPICS[preferred_code], TOPICS[rarely_read_code]
    # 固定输入产生固定哈希顺序；不使用全局随机状态，也不按R或原始行序取前四篇。
    identity = [SELECTION_METHOD, materials.deployment_id, materials.workbook_sha256,
                participant_id, preferred_code, rarely_read_code]
    seed = hashlib.sha256(json.dumps(identity, ensure_ascii=False, separators=(",", ":")).encode("utf-8")).digest()
    response = {
        "Status": "ok",
        "Deployment_ID": materials.deployment_id,
        "Pool_SHA256": materials.workbook_sha256,
        "Assignment_ID": "",
        "Preferred_Code": preferred_code,
        "Preferred_Topic": preferred,
        "Rarely_Read_Code": rarely_read_code,
        "Rarely_Read_Topic": rarely_read,
        "Returned_Count": 12,
    }
    selected_ids = []
    for sheet_name, prefix in CATEGORIES:
        pool_key = (sheet_name, preferred, "" if sheet_name == "Normal" else rarely_read)
        candidates = materials.pools[pool_key]
        def draw_key(article):
            payload = seed + b"\x00" + sheet_name.encode("utf-8") + b"\x00" + article.article_id.encode("utf-8")
            return hashlib.sha256(payload).digest(), article.article_id
        for position, article in enumerate(sorted(candidates, key=draw_key)[:4], 1):
            stem = f"{prefix}_Article{position}"
            response[f"{stem}_ID"] = article.article_id
            response[f"{stem}_Title"] = article.title
            response[f"{stem}_Text"] = article.text
            response[f"{stem}_Topic"] = article.primary_topic
            selected_ids.append(article.article_id)
    response["Assignment_ID"] = hashlib.sha256(seed + json.dumps(selected_ids, separators=(",", ":")).encode("utf-8")).hexdigest()
    return response


def create_app(base_dir: Path = BASE_DIR) -> Flask:
    materials = load_materials(Path(base_dir))
    application = Flask(__name__)
    application.config.update(MAX_CONTENT_LENGTH=16 * 1024, JSON_SORT_KEYS=False)
    application.json.ensure_ascii = False
    application.json.sort_keys = False

    @application.after_request
    def response_headers(response):
        response.headers["Cache-Control"] = "no-store"
        response.headers["X-Content-Type-Options"] = "nosniff"
        return response

    @application.errorhandler(InputError)
    def input_error(error):
        return jsonify(Status="error", Error_Code=error.code, Error_Message=error.message, Error_Message_ZH=error.message_zh), error.status

    @application.errorhandler(HTTPException)
    def http_error(error):
        return jsonify(Status="error", Error_Code=f"HTTP_{error.code}", Error_Message=error.name, Error_Message_ZH="请求路径、方法或大小不符合接口要求。"), error.code

    @application.get("/")
    @application.get("/health")
    def health():
        return jsonify(Status="ready", Deployment_ID=materials.deployment_id, Pool_SHA256=materials.workbook_sha256,
                       Normal_Count=materials.counts["Normal"], Cautious_Count=materials.counts["Cautious"],
                       Exploratory_Count=materials.counts["Exploratory"])

    @application.post("/generate-recommendation")
    def generate_recommendation():
        if not request.is_json:
            raise InputError("JSON_REQUIRED", "Use Content-Type application/json.", "请求格式必须为application/json。", 415)
        try:
            data = request.get_json()
        except BadRequest:
            raise InputError("MALFORMED_JSON", "The request body is not valid JSON.", "请求体不是合法JSON。") from None
        preferred, rarely_read, participant_id = parse_request(data)
        return jsonify(assign_articles(materials, preferred, rarely_read, participant_id))

    return application


app = create_app()

if __name__ == "__main__":
    # 本机检查入口；Railway使用railpack.json中的Gunicorn启动命令。
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "5000")), debug=False)
