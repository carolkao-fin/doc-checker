"""呼叫 Claude 做語意層級的檢查：內文 vs 表格 vs Excel 數字是否一致、誤植、與範例格式慣例比對。"""
from __future__ import annotations

from typing import Literal

import anthropic
from pydantic import BaseModel, Field

from .rules import Issue

MODELS = {
    "Claude Opus 5.5（建議）": "claude-opus-5-5",
    "Claude Sonnet 5.5（較快、較便宜）": "claude-sonnet-5-5",
    "Claude Haiku 5.5（最便宜）": "claude-haiku-5-5",
}


class LLMIssue(BaseModel):
    location: str = Field(description="區塊編號，如 P12、T3；跨多處時填最主要的那一個")
    category: Literal["數字不符", "誤植錯字", "圖表引用", "格式", "用語一致性", "其他"]
    severity: Literal["高", "中", "低"]
    quote: str = Field(description="從該區塊原文逐字複製的片段（10~40字），用於定位，不可改寫")
    problem: str = Field(description="問題說明")
    suggestion: str = Field(description="建議修改方式或正確內容")
    evidence: str = Field(description="依據，例如『Excel 工作表 銷售 C12 = 1,234』或『表3-2 第2列』；無則留空")


class LLMResult(BaseModel):
    issues: list[LLMIssue]


SYSTEM = """你是台灣研究機構的報告校稿專家，負責在報告送出前抓出錯誤。
使用者會提供：
1. 待檢查的 Word 文件，每個區塊前有編號（[P#] 段落、[T#] 表格）。
2. 附件 Excel 資料（原始數據，含工作表與儲存格座標）。
3. 過去的範例文件（格式與寫法的標準）。
4. 使用者自訂的檢查重點（可能沒有）。

請找出：
- 數字不符：內文提到的數字、百分比、年增率、排名、年份，與文件中表格或 Excel 原始資料對不上；表格內加總、小計、占比算錯。成長率等可自行驗算，驗算時寫出算式。
- 誤植錯字：錯字、公司或機構名稱前後不一致、單位錯誤（億/萬、%/百分點）、年份格式不一致（民國/西元混用）。
- 圖表引用：內文說「如表X所示」但表X內容不支持該敘述，或引用到錯的表。
- 格式：與範例相比，標題層級、表標題、資料來源寫法、數字與單位寫法等慣例不一致。
- 用語一致性：同一概念前後用詞不同。

原則：
- 只回報有具體依據的問題，不要回報風格偏好或可改可不改的修辭。
- quote 必須是該區塊原文中確實存在的連續文字，逐字複製。
- 數字不符要在 evidence 寫出兩邊的數值與出處。
- 沒有問題就回傳空清單。"""


def verify_key(api_key: str) -> str | None:
    """回傳 None 表示金鑰可用，否則回傳錯誤訊息。"""
    try:
        anthropic.Anthropic(api_key=api_key, max_retries=1).models.retrieve("claude-opus-5-5")
        return None
    except anthropic.AuthenticationError:
        return "API 金鑰無效，請確認是否複製完整。"
    except anthropic.PermissionDeniedError:
        return "此金鑰沒有權限使用 Claude Opus 5.5。"
    except anthropic.APIConnectionError:
        return "無法連線到 Anthropic API，請檢查網路。"
    except anthropic.APIStatusError as e:
        return f"驗證失敗（{e.status_code}）：{e.message}"


def build_user_content(doc_text: str, excel_texts: list[str], example_texts: list[str], extra: str) -> str:
    parts = ["<待檢查文件>\n" + doc_text + "\n</待檢查文件>"]
    if excel_texts:
        parts.append("<附件Excel>\n" + "\n\n".join(excel_texts) + "\n</附件Excel>")
    if example_texts:
        parts.append("<過去範例>\n" + "\n\n---\n\n".join(example_texts) + "\n</過去範例>")
    if extra.strip():
        parts.append("<使用者自訂檢查重點>\n" + extra.strip() + "\n</使用者自訂檢查重點>")
    parts.append("請依系統指示檢查，回傳所有問題。")
    return "\n\n".join(parts)


def count_tokens(api_key: str, model: str, content: str) -> int:
    client = anthropic.Anthropic(api_key=api_key)
    return client.messages.count_tokens(
        model=model, system=SYSTEM, messages=[{"role": "user", "content": content}]
    ).input_tokens


def run_llm_check(api_key: str, model: str, content: str, effort: str = "high") -> list[Issue]:
    client = anthropic.Anthropic(api_key=api_key)
    kwargs = {}
    if model in ("claude-opus-5-5", "claude-sonnet-5-5"):
        # 安全分類器誤判拒答時，由伺服器自動改用備援模型重跑
        kwargs = {"betas": ["server-side-fallback-2026-07-01"], "fallbacks": "default"}
    with client.beta.messages.stream(
        model=model,
        max_tokens=64000,
        system=SYSTEM,
        output_config={"effort": effort},
        output_format=LLMResult,
        messages=[{"role": "user", "content": content}],
        **kwargs,
    ) as stream:
        msg = stream.get_final_message()

    if msg.stop_reason == "refusal":
        raise RuntimeError("Claude 拒絕處理此文件（安全機制）。")
    if msg.stop_reason == "max_tokens":
        raise RuntimeError("回覆超過長度上限，請分章節上傳或減少附件。")
    result: LLMResult = msg.parsed_output
    return [Issue(location=i.location, category=i.category, severity=i.severity, quote=i.quote,
                  problem=i.problem, suggestion=i.suggestion, evidence=i.evidence, source="Claude")
            for i in result.issues]
