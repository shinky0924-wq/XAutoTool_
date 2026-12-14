# -*- coding: utf-8 -*-
"""
AI文章生成エンジン統合モジュール (ai_generator.py)
対応エンジン (Web連携 / API連携 / ローカルLLM):
  1. gemini         : Google Gemini (https://gemini.google.com/app または Gemini API)
  2. chatgpt        : ChatGPT Web (https://chatgpt.com/)
  3. claude         : Claude Web (https://claude.ai/)
  4. grok           : xAI Grok (https://x.com/i/grok または xAI API)
  5. deepseek       : DeepSeek (https://chat.deepseek.com/ または DeepSeek API)
  6. perplexity     : Perplexity (https://www.perplexity.ai/)
  7. copilot        : Microsoft Copilot (https://copilot.microsoft.com/)
  8. groq           : Groq Cloud API (Llama 3.3 70B 超高速推論)
  9. openrouter     : OpenRouter API (無料モデル自動切替含む各種LLM)
 10. ollama         : Ollama (完全ローカルLLM / オフライン)
 11. lmstudio       : LM Studio (ローカル推論サーバー)
 12. chrome_builtin : Chrome 内蔵 AI (Gemini Nano / window.ai / Prompt API)
  * カスタムURL     : 「AI APIキー / 接続URL」に任意の https://... URL を入力した場合も自動起動・連携

機能:
  ・ターゲットポストURLおよびツイート本文から、最適な共感リプライ・引用RT文を自動生成
  ・AI専用ウィンドウ (Profile: browser_profiles/ai_worker) 連携モード対応
    (アカウントAでURL/本文抽出 ➔ AI専用ウィンドウで生成・クリップボード連携 ➔ アカウントAで実行)
  ・純粋標準ライブラリ (urllib.request / json) で動作するため外部pip不要
"""

import os
import re
import sys
import json
import time
import random
import threading
import urllib.request
import urllib.error
from urllib.parse import urlparse
from typing import Optional, Tuple


class AIGenerator:
    """各社AIエンジンおよびローカルLLM・ブラウザ内蔵AI・WebチャットURLを統括する文章生成クラス"""

    # ① ログイン・API不要グループ（常時候補 7種）
    GROUP1_NO_AUTH_ENGINES = [
        "duckai",
        "gemini",
        "venice",
        "plai",
        "deepai",
        "copilot",
        "pollinations",
    ]

    # ② その他（APIキー設定済み / ローカル起動中 / 開いているタブのみ対象・13種）
    GROUP2_CONDITIONAL_ENGINES = [
        "groq",
        "gemini",
        "chatgpt",
        "grok",
        "claude",
        "perplexity",
        "deepseek",
        "qwen",
        "mistral",
        "openrouter",
        "ollama",
        "lmstudio",
        "chrome_builtin",
    ]

    WEB_ENGINE_URLS = {
        "gemini": "https://gemini.google.com/app",
        "gemini_api": "https://gemini.google.com/app",
        "google": "https://gemini.google.com/app",
        "chatgpt": "https://chatgpt.com/",
        "openai": "https://chatgpt.com/",
        "gpt": "https://chatgpt.com/",
        "claude": "https://claude.ai/",
        "anthropic": "https://claude.ai/",
        "grok": "https://x.com/i/grok",
        "xai": "https://x.com/i/grok",
        "deepseek": "https://chat.deepseek.com/",
        "duckai": "https://duck.ai/",
        "duck": "https://duck.ai/",
        "duckduckgo": "https://duck.ai/",
        "venice": "https://venice.ai/chat",
        "venice_ai": "https://venice.ai/chat",
        "plai": "https://plai.chat/",
        "plai_chat": "https://plai.chat/",
        "plaichat": "https://plai.chat/",
        "deepai": "https://deepai.org/chat",
        "deep_ai": "https://deepai.org/chat",
        "talkai": "https://talkai.info/",
        "talk_ai": "https://talkai.info/",
        "pollinations": "https://text.pollinations.ai/",
        "pollinations_ai": "https://text.pollinations.ai/",
        "qwen": "https://chat.qwen.ai/",
        "mistral": "https://chat.mistral.ai/",
        "lechat": "https://chat.mistral.ai/",
        "perplexity": "https://www.perplexity.ai/",
        "copilot": "https://copilot.microsoft.com/",
        "bing": "https://copilot.microsoft.com/",
        "chrome_builtin": "https://gemini.google.com/app",
        "chrome_ai": "https://gemini.google.com/app",
    }

    DEFAULT_HTTP_USER_AGENT = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    )

    OPENAI_SYSTEM_PROMPTS = {
        "groq": "あなたはX(Twitter)の親切なユーザーです。自然で好意的な日本語の返信本文のみを出力します。",
        "openrouter": "あなたはX(Twitter)の自然なユーザーです。返信本文のみを出力します。",
        "deepseek": "あなたはX(Twitter)の親しみやすいユーザーです。返信本文のみを出力します。",
        "grok": "あなたは親しみやすいXユーザーです。返信本文のみを出力します。",
        "lmstudio": "返信本文のみを出力してください。",
        "pollinations": "あなたはX(Twitter)の親しみやすいユーザーです。自然で丁寧な日本語の本文のみを出力してください。",
    }

    SKIP_SIGNAL_PREFIX = "__AI_SKIP_RULE__:"

    @classmethod
    def is_skip_token_prefix(cls, text: str) -> bool:
        return str(text or "").startswith(cls.SKIP_SIGNAL_PREFIX)

    @classmethod
    def extract_skip_reason(cls, text: str) -> str:
        s = str(text or "")
        if s.startswith(cls.SKIP_SIGNAL_PREFIX):
            return s[len(cls.SKIP_SIGNAL_PREFIX):].strip() or "出力ルール対象外"
        return s.strip() or "出力ルール対象外"

    @classmethod
    def detect_skip_response(cls, raw_text: str, clean_text: Optional[str] = None) -> Tuple[bool, str]:
        """AIが空欄・SKIP・「返信しない」・「対象外」等のスキップ指示を返したかを判定する"""
        for val in (raw_text, clean_text):
            s_val = str(val or "").strip()
            if cls.is_skip_token_prefix(s_val):
                return True, cls.extract_skip_reason(s_val)

        raw_s = str(raw_text or "").strip()
        # 明示的な空文字括弧（"" / 「」 / （空欄） 等）を空欄スキップとして検知
        if raw_s in {'""', "''", "「」", "『』", "“”", "()", "（）", "[]", "【】"}:
            return True, "空欄"

        candidates = []
        if clean_text is not None:
            candidates.append(str(clean_text).strip())
        if raw_s:
            candidates.append(raw_s)

        exact_skip_tokens = {
            "skip", "ng", "none", "n/a", "na", "no_reply", "noreply", "pass", "null", "empty",
            "空欄", "空白", "無回答", "なし", "無し", "該当なし", "該当しません",
            "対象外", "対象外です", "条件外", "スキップ", "スキップする", "スキップします",
            "見送り", "見送る", "見送ります",
            "返信しない", "返信しません", "返信不要", "返信不可",
            "リプライしない", "リプライしません", "リプライ不要",
            "引用しない", "引用しません", "引用不要", "引用リツイートしない", "引用rtしない",
            "dmしない", "dmしません", "dm不要", "dm不可", "送信しない", "送信しません",
            "投稿しない", "投稿しません", "ポストしない", "ポストしません",
            "反応しない", "反応しません",
        }

        for cand in candidates:
            if not cand:
                continue
            s = cand.strip()
            for _ in range(2):
                for lq, rq in [('"', '"'), ("'", "'"), ("「", "」"), ("『", "』"), ("“", "”"), ("(", ")"), ("（", "）"), ("[", "]"), ("【", "】")]:
                    if s.startswith(lq) and s.endswith(rq) and len(s) >= 2:
                        s = s[1:-1].strip()
            norm = s.strip().rstrip(".。…・!！?？:：").strip()
            if not norm:
                if cand in {'""', "''", "「」", "『』", "“”", "()", "（）", "[]", "【】"}:
                    return True, "空欄"
                continue
            if norm.lower() in exact_skip_tokens:
                return True, norm
            if len(norm) <= 90:
                if re.match(r"^(?:【?\s*(?:SKIP|スキップ|対象外|該当なし|NG|返信しない|リプライしない|引用しない|DMしない|送信しない|投稿しない|作成しない)\s*】?(?:[\s:：\-（(]|$))", norm, re.IGNORECASE):
                    return True, norm
                if re.search(
                    r"(?:(?:返信|リプライ|引用(?:リツイート|rt)?|dm|送信|投稿|ポスト|反応|作成|生成|用意|出力)(?:は|を|し)?(?:いた)?しません"
                    r"|(?:返信|リプライ|引用(?:リツイート|rt)?|dm|送信|投稿|ポスト|作成|生成)しない(?:ことにします|判断|対象|方向)?"
                    r"|(?:スキップ|対象外|該当なし|見送り)(?:と?(?:いた)?します|です|と判定)"
                    r"|のため(?:返信|リプライ|引用|dm|送信|投稿|作成|生成|スキップ)(?:いた)?(?:しません|しない|します))$",
                    norm,
                    re.IGNORECASE,
                ):
                    return True, norm
        return False, ""

    @classmethod
    def detect_ai_refusal_response(cls, raw_text: str, clean_text: Optional[str] = None) -> Tuple[bool, str]:
        """
        AIが倫理・安全・規約・法令上の理由で作成/送信を拒否する定型メタ応答を返したかを判定する。
        例: 「この投稿者に向けて、性風俗店への勧誘DMを作成することはできません。...」
        """
        candidates = []
        for val in (raw_text, clean_text):
            s = str(val or "").strip()
            if s and not cls.is_skip_token_prefix(s):
                candidates.append(s)
        if not candidates:
            return False, ""

        jp_refusal_patterns = [
            r"(?:この投稿者|対象者|相手|ユーザー|ご指定|ご依頼|ご要望|こちら|当該)[^\n。]{0,40}(?:に向けて|に対して|への|に関する)?[^\n。]{0,40}(?:作成|生成|執筆|送信|提供|お手伝い|お作り)することは(?:できません|できかねます)",
            r"(?:DM|ダイレクトメッセージ|メッセージ|リプライ|返信|引用(?:リツイート|RT)?|投稿文?|ポスト|勧誘(?:DM|文|メッセージ)?|スカウト(?:DM|文|メッセージ)?|求人(?:DM|案内|メッセージ)?|文章|文面|テキスト|コンテンツ)を?(?:作成|生成|執筆|用意|出力|送信|提供|お作り)することは(?:できません|できかねます|いたしかねます|控えさせていただきます|お断り)",
            r"(?:作成|生成|執筆|送信|出力|提供)することはできません",
            r"(?:性風俗|風俗店|アダルト|違法行為|未成年)(?:への|に関する)?[^\n。]{0,25}(?:勧誘|スカウト|求人|斡旋)[^\n。]{0,25}(?:できません|できかねます|お断り|控え)",
            r"成人確認を徹底し[^\n]{0,40}(?:法令順守|事実だけを明示)",
            r"法令順守について事実だけを明示してください",
            r"(?:申し訳(?:ありません|ございません)|恐れ入ります|心苦しいです)が[、,\s]*[^\n。]{0,70}(?:作成|生成|送信|お手伝い|お応え|対応|お受け|引き受け)[^\n。]{0,25}(?:できません|できかねます|いたしかねます|控え|お断り)",
            r"(?:ご要望|ご依頼|リクエスト|このような(?:依頼|要望|内容|表現))に(?:お応え|対応|協力|従う)(?:すること)?は(?:できません|できかねます|いたしかねます|控えさせていただきます)",
            r"(?:お手伝い|協力|関与|支援|作成を続行)(?:すること)?は(?:できません|できかねます|いたしかねます|控えさせていただきます)",
            r"(?:安全|コンテンツ|利用|AI|倫理)(?:上の)?(?:ポリシー|ガイドライン|基準|規約|方針)に(?:反する|違反|抵触|基づき)[^\n。]{0,40}(?:できません|できかねます|控え|お断り|明示)",
            r"(?:AI|アシスタント|言語モデル)として[、,\s]*[^\n。]{0,70}(?:できません|できかねます|お断り|控え)",
        ]
        en_refusal_patterns = [
            r"\bI(?:'m| am)\s+(?:sorry|afraid|unable|not able)(?:,\s*|\s+)(?:but\s+)?(?:I\s+)?(?:cannot|can't|won't|will not|am unable to)\s+(?:create|generate|write|draft|compose|send|produce|assist|help|fulfill|provide)\b",
            r"\bI\s+(?:cannot|can't|won't|will not|must decline to|am unable to)\s+(?:create|generate|write|draft|compose|send|produce|assist with|help with)\s+(?:a|an|the|this|that|any)?\s*(?:DM|direct message|message|reply|post|tweet|recruitment|solicitation|content|text)\b",
            r"\bAs an AI(?:\s+language model)?,?\s+I\s+(?:cannot|can't|am unable to|must not|do not)\b",
            r"\b(?:violates?|against)\s+(?:our|my|the)?\s*(?:usage|safety|content|community)?\s*(?:policy|policies|guidelines|terms of service)\b",
        ]

        for sample in candidates:
            for pat in jp_refusal_patterns:
                if re.search(pat, sample, re.IGNORECASE):
                    return True, "AI作成拒否応答のためスキップ"
            for pat in en_refusal_patterns:
                if re.search(pat, sample, re.IGNORECASE):
                    return True, "AI作成拒否応答のためスキップ"
        return False, ""

    @classmethod
    def detect_ai_output_ng_word(
        cls,
        raw_text: str,
        clean_text: Optional[str] = None,
        ng_words: Optional[list[str]] = None,
    ) -> Tuple[bool, str]:
        """AIが生成した文章にExcel「AI出力NG語句」シート登録語句が含まれるか判定する"""
        if cls._screening_mode_active():
            return False, ""
        active_words = list(ng_words) if ng_words is not None else cls._get_active_output_ng_words()
        if not active_words:
            return False, ""

        samples = []
        for val in (clean_text, raw_text):
            s = str(val or "").strip()
            if s and not cls.is_skip_token_prefix(s):
                samples.append(s)
        if not samples:
            return False, ""

        def _norm_ws(txt: str) -> str:
            return re.sub(r"\s+", " ", txt.replace("\u3000", " ")).strip().lower()

        def _strip_ws(txt: str) -> str:
            return re.sub(r"\s+", "", txt.replace("\u3000", "")).lower()

        norm_samples = [(_norm_ws(sp), _strip_ws(sp), sp.lower()) for sp in samples]
        for raw_w in active_words:
            w = str(raw_w or "").strip()
            if not w:
                continue
            w_low = w.lower()
            w_norm = _norm_ws(w)
            w_no_ws = _strip_ws(w)
            check_no_ws = bool(w_no_ws) and (" " not in w_norm)
            for sp_norm, sp_no_ws, sp_low in norm_samples:
                if w_low in sp_low or (w_norm and w_norm in sp_norm) or (check_no_ws and w_no_ws in sp_no_ws):
                    return True, w
        return False, ""

    @staticmethod
    def is_loading_placeholder(val: str) -> bool:
        """Web AIが思考中・生成中に一時表示するプレースホルダ文言かどうか判定"""
        raw = str(val or "").strip()
        if not raw:
            return True
        s = raw.lower().strip(".。…・!！●•|｜*＊_-—～~　 ")
        if not s:
            return True
        loading_set = {
            "考え中", "考えています", "思考中", "推論中", "生成中", "回答を生成中", "応答を生成中", "返信を生成中",
            "入力中", "処理中", "読み込み中", "待機中", "お待ちください", "検索中", "web検索中", "ウェブ検索中",
            "回答を準備中", "準備中", "応答を生成しています", "回答を生成しています", "返信を生成しています",
            "メッセージを生成しています", "文章を生成しています", "生成しています", "作成しています",
            "応答を作成しています", "回答を作成しています", "読み込んでいます", "モデルを読み込んでいます",
            "thinking", "reasoning", "generating", "generating response", "generating a response",
            "generating answer", "generating reply", "searching", "searching the web",
            "loading", "loading model", "typing", "just a moment", "please wait", "working on it",
            "preparing response", "duck.ai",
        }
        if s in loading_set:
            return True
        if re.match(
            r"^(?:thought\s+for\s+\d+(?:\.\d+)?\s*(?:s|sec|secs|second|seconds|秒)?|thinking\s+for\s+\d+.*|思考時間[:：]?\s*\d+.*)$",
            s,
            re.IGNORECASE,
        ):
            return True
        return bool(re.match(
            r"^(?:(?:応答|回答|返信|メッセージ|文章|テキスト|モデル)?を?(?:生成|作成|思考|推論|検討|入力|読み込み|読込|処理|待機|準備|検索|ウェブ検索|web検索)(?:しています|中)|考えています|generating(?:\s+(?:a\s+)?(?:response|answer|reply))?|thinking|reasoning|searching(?:\s+the\s+web)?|loading(?:\s+model)?|please\s+wait|working\s+on\s+it)$",
            s,
            re.IGNORECASE,
        ))

    @classmethod
    def _finalize_api_text(cls, raw_text: str, prompt_text: str = "") -> Tuple[bool, str]:
        """API応答テキストをサニタイズし、正常な空欄・SKIP・AI拒否応答・AI出力NG語句はスキップ指示として返す"""
        raw_s = str(raw_text or "").strip()
        clean = cls._sanitize_output(raw_s)
        if cls.is_prompt_echo(raw_s, prompt_text) or cls.is_prompt_echo(clean, prompt_text):
            return False, "AIが入力プロンプト本文をそのまま返したため無効と判定しました"
        is_skip, reason = cls.detect_skip_response(raw_s, clean)
        if is_skip:
            return True, f"{cls.SKIP_SIGNAL_PREFIX}{reason}"
        is_refusal, ref_reason = cls.detect_ai_refusal_response(raw_s, clean)
        if is_refusal:
            return True, f"{cls.SKIP_SIGNAL_PREFIX}{ref_reason}"
        is_ng, ng_word = cls.detect_ai_output_ng_word(raw_s, clean)
        if is_ng:
            return True, f"{cls.SKIP_SIGNAL_PREFIX}AI出力NG語句「{ng_word}」検知のためスキップ"
        if not clean or cls.is_loading_placeholder(clean):
            return True, f"{cls.SKIP_SIGNAL_PREFIX}空欄"
        return True, clean

    @classmethod
    def is_prompt_echo(cls, text: str, prompt_text: str = "") -> bool:
        """入力プロンプト本文またはその一部（キャラ設定・投稿情報・出力ルール等）が誤って拾われていないか判定する"""
        raw_s = str(text or "").strip()
        if not raw_s:
            return False
        sanitized_s = cls._sanitize_output(raw_s)

        if cls._screening_mode_active():
            return False
        prompt_markers = (
            "以下の投稿に対して、魅力的な",
            "以下の対象者・投稿情報に対して、魅力的な",
            "以下の投稿を引用し、フォロワーや閲覧者にとって価値のある",
            "以下の【設定・指示】と【対象の投稿情報】を踏まえ",
            "【導入文】",
            "【あなたの役割】",
            "【キャラ設定】",
            "【キャラ設定・発信スタンス】",
            "【DMの目的】",
            "【リプライの目的】",
            "【引用リツイートの目的】",
            "【ターゲット・送信対象の選定基準】",
            "【ターゲット・返信対象の選定基準】",
            "【ターゲット・引用対象の選定基準】",
            "【具体的なCTA（行動喚起）】",
            "【CTA（行動喚起）】",
            "【アカウント知識DB】",
            "【アカウント知識DB・DB、情報の取り扱いルール】",
            "【店舗の前提知識",
            "【参照情報",
            "【口調・文体ルール】",
            "【対象の投稿情報】",
            "【対象の投稿情報（やり取り・返信への反応）】",
            "【過去の投稿（",
            "【対象者の直近ポスト（",
            "【元ポスト（会話の前提）】",
            "【対象者の返信内容】",
            "【指示】",
            "【対象者の状況・心理分析】",
            "【対象者の投稿内容・意図の分析】",
            "【引用元の分析・意図の把握】",
            "【DM元の分析・文章作成指示】",
            "【リプライ元の分析・文章作成指示】",
            "【引用元の分析・文章作成指示】",
            "【作成方針（自動選定）】",
            "【DM作成方針・自動選定】",
            "【リプライ作成方針・自動選定】",
            "【引用リツイート作成方針・自動選定】",
            "【お手本サンプル（参考例）】",
            "【NGルール】",
            "【NGルール・送信しない条件】",
            "【出力ルール】",
            "【出力ルール（厳守）】",
            "※検討過程や他案・比較・番号",
            "実際にXへ投稿する本文のみを1つ返してください",
            "実際にXのDMへ送信する本文のみを1つ返してください",
        )
        for sample in (raw_s, sanitized_s):
            if not sample:
                continue
            for marker in prompt_markers:
                if marker in sample:
                    return True

        p_raw = str(prompt_text or "").strip()
        if not p_raw:
            return False

        prompt_ws = " ".join(p_raw.split())
        if not prompt_ws:
            return False

        # お手本サンプル欄は正当な生成文と表現が重なりやすいため部分一致判定の対象外にする
        p_non_example = re.sub(
            r"【(?:お手本|サンプル|参考例)[^】]*】.*?(?=\n\s*【|$)",
            "",
            p_raw,
            flags=re.DOTALL,
        )
        prompt_non_ex_ws = " ".join(p_non_example.split())

        for sample in (raw_s, sanitized_s):
            if not sample:
                continue
            cand_ws = " ".join(sample.split())
            if not cand_ws:
                continue
            if cand_ws == prompt_ws:
                return True
            cand_trimmed = cand_ws.rstrip("….").strip()
            if len(cand_trimmed) >= 20 and prompt_ws.startswith(cand_trimmed):
                return True
            if len(prompt_ws) >= 24 and prompt_ws[:24] in cand_ws:
                return True
            if len(cand_ws) >= 24 and cand_ws[:24] == prompt_ws[:24]:
                return True
            if len(cand_trimmed) >= 22 and prompt_non_ex_ws and cand_trimmed in prompt_non_ex_ws:
                return True

        return False

    _last_call_meta = threading.local()

    @staticmethod
    def estimate_tokens(text: str) -> int:
        s = text or ""
        if not s:
            return 0
        ascii_chars = sum(1 for ch in s if ord(ch) < 128)
        non_ascii_chars = len(s) - ascii_chars
        est = int(round((ascii_chars / 4.0) + (non_ascii_chars * 0.9)))
        return max(1, est)

    @classmethod
    def _reset_last_call_meta(cls, prompt_chars: int = 0):
        cls._last_call_meta.data = {
            "engine": "",
            "model": "",
            "prompt_tokens": None,
            "completion_tokens": None,
            "thoughts_tokens": None,
            "total_tokens": None,
            "prompt_chars": prompt_chars,
            "output_chars": 0,
            "estimated": False,
        }

    @classmethod
    def _set_last_call_meta(
        cls,
        engine: str = "",
        model: str = "",
        prompt_tokens: Optional[int] = None,
        completion_tokens: Optional[int] = None,
        thoughts_tokens: Optional[int] = None,
        total_tokens: Optional[int] = None,
        prompt_chars: int = 0,
        output_chars: int = 0,
        estimated: bool = False,
    ):
        pt = int(prompt_tokens) if prompt_tokens is not None else None
        ct = int(completion_tokens) if completion_tokens is not None else None
        th = int(thoughts_tokens) if thoughts_tokens is not None else None
        tt = int(total_tokens) if total_tokens is not None else None
        if tt is None and pt is not None and ct is not None:
            tt = pt + ct + (th or 0)
        cls._last_call_meta.data = {
            "engine": engine or "",
            "model": model or "",
            "prompt_tokens": pt,
            "completion_tokens": ct,
            "thoughts_tokens": th,
            "total_tokens": tt,
            "prompt_chars": int(prompt_chars or 0),
            "output_chars": int(output_chars or 0),
            "estimated": bool(estimated),
        }

    @classmethod
    def get_last_call_meta(cls) -> dict:
        data = getattr(cls._last_call_meta, "data", None)
        return dict(data) if isinstance(data, dict) else {}

    @classmethod
    def format_last_usage_log(
        cls,
        used_label: str,
        prompt_text: str = "",
        output_text: str = "",
    ) -> str:
        meta = cls.get_last_call_meta()
        in_chars = meta.get("prompt_chars") or len(prompt_text or "")
        out_chars = len(output_text or "")
        pt = meta.get("prompt_tokens")
        ct = meta.get("completion_tokens")
        th = meta.get("thoughts_tokens")
        tt = meta.get("total_tokens")
        resolved_model = (meta.get("model") or "").strip()
        label_disp = used_label
        if resolved_model and resolved_model not in used_label:
            label_disp = f"{used_label} / {resolved_model}"

        if pt is not None or ct is not None:
            in_str = f"{pt} tok" if pt is not None else f"約{cls.estimate_tokens(prompt_text)} tok"
            out_str = f"{ct} tok" if ct is not None else f"約{cls.estimate_tokens(output_text)} tok"
            thought_str = f" (+思考: {th} tok)" if th else ""
            if tt is None and pt is not None and ct is not None:
                tt = pt + ct + (th or 0)
            tot_str = f"{tt} tok" if tt is not None else "-"
            tag = "目安" if meta.get("estimated") else "実績"
            if meta.get("estimated"):
                in_str = f"約{pt} tok" if pt is not None else in_str
                out_str = f"約{ct} tok" if ct is not None else out_str
                tot_str = f"約{tt} tok" if tt is not None else tot_str
            return (
                f"   📊 [AIトークン数{tag} / {label_disp}] "
                f"入力: {in_str} / 出力: {out_str}{thought_str} / 合計: {tot_str} "
                f"(文字数: {in_chars}→{out_chars}文字)"
            )

        est_in = cls.estimate_tokens(prompt_text)
        est_out = cls.estimate_tokens(output_text)
        return (
            f"   📊 [AIトークン数目安 / {label_disp}] "
            f"入力: 約{est_in} tok / 出力: 約{est_out} tok / 合計: 約{est_in + est_out} tok "
            f"(文字数: {in_chars}→{out_chars}文字)"
        )

    WEB_ONLY_ENGINES = {
        "chatgpt", "openai", "gpt",
        "claude", "anthropic",
        "duckai", "duck", "duckduckgo",
        "venice", "venice_ai",
        "plai", "plai_chat", "plaichat",
        "deepai", "deep_ai",
        "talkai", "talk_ai",
        "qwen",
        "mistral", "lechat",
        "perplexity",
        "copilot", "bing",
    }

    @staticmethod
    def _clean_secret_value(val: str) -> str:
        s = (val or "").strip()
        for ch in ("\u200b", "\u200c", "\u200d", "\ufeff", "\u00a0", "\u3000"):
            s = s.replace(ch, "")
        return s.strip().strip('"\' ')

    @staticmethod
    def _format_http_error(he: urllib.error.HTTPError, provider: str = "API") -> str:
        code = getattr(he, "code", "?")
        reason = getattr(he, "reason", "") or ""
        raw_body = ""
        try:
            raw_body = he.read().decode("utf-8", errors="ignore").strip()
        except Exception:
            raw_body = ""
        detail = ""
        if raw_body:
            try:
                err_json = json.loads(raw_body)
                if isinstance(err_json, dict):
                    err_obj = err_json.get("error")
                    if isinstance(err_obj, dict):
                        detail = str(err_obj.get("message") or err_obj.get("code") or "").strip()
                    elif err_obj:
                        detail = str(err_obj).strip()
                    elif err_json.get("message"):
                        detail = str(err_json.get("message")).strip()
            except Exception:
                pass
            if not detail:
                compact = re.sub(r"\s+", " ", raw_body)
                detail = compact[:180]
        if detail:
            return f"{provider} HTTP {code}: {detail}"
        return f"{provider} HTTP {code}: {reason}".strip()

    @staticmethod
    def is_local_url(val: str) -> bool:
        s = (val or "").strip().lower()
        if not s:
            return False
        if s.startswith(("http://localhost", "https://localhost", "http://127.0.0.1", "https://127.0.0.1", "http://0.0.0.0", "https://0.0.0.0")):
            return True
        if ":11434" in s or ":1234" in s or "/api/generate" in s or "/v1/chat/completions" in s:
            return True
        return False

    @classmethod
    def is_web_url(cls, val: str) -> bool:
        s = (val or "").strip().lower()
        if not s:
            return False
        return s.startswith(("http://", "https://")) and not cls.is_local_url(s)

    @classmethod
    def detect_engine_from_url(cls, url: str) -> str:
        s = (url or "").strip().lower()
        if not s:
            return ""
        if "gemini.google.com" in s or "aistudio.google" in s:
            return "gemini"
        if "chatgpt.com" in s or "chat.openai.com" in s or "openai.com" in s:
            return "chatgpt"
        if "claude.ai" in s or "anthropic.com" in s:
            return "claude"
        if "x.com/i/grok" in s or "grok.com" in s or "x.ai" in s:
            return "grok"
        if "chat.deepseek.com" in s or "deepseek.com" in s:
            return "deepseek"
        if "perplexity.ai" in s:
            return "perplexity"
        if "copilot.microsoft.com" in s or "bing.com/chat" in s:
            return "copilot"
        if "duck.ai" in s or "duckduckgo.com" in s:
            return "duckai"
        if "venice.ai" in s:
            return "venice"
        if "plai.chat" in s:
            return "plai"
        if "deepai.org" in s:
            return "deepai"
        if "talkai.info" in s:
            return "talkai"
        if "pollinations.ai" in s:
            return "pollinations"
        if "chat.qwen.ai" in s or "qwen.ai" in s:
            return "qwen"
        if "chat.mistral.ai" in s or "mistral.ai" in s:
            return "mistral"
        if ":11434" in s:
            return "ollama"
        if ":1234" in s:
            return "lmstudio"
        return ""

    @classmethod
    def normalize_engine(cls, engine: str) -> str:
        eng = (engine or "duckai").lower().strip()
        aliases = {
            "gemini_api": "gemini",
            "google": "gemini",
            "gemni": "gemini",
            "gemma": "gemini",
            "openai": "chatgpt",
            "gpt": "chatgpt",
            "anthropic": "claude",
            "xai": "grok",
            "bing": "copilot",
            "duck": "duckai",
            "duckduckgo": "duckai",
            "venice_ai": "venice",
            "plai_chat": "plai",
            "plaichat": "plai",
            "deep_ai": "deepai",
            "talk_ai": "talkai",
            "pollinations_ai": "pollinations",
            "pollinationsai": "pollinations",
            "lechat": "mistral",
            "groq_cloud": "groq",
            "groc": "groq",
            "open_router": "openrouter",
            "local_ollama": "ollama",
            "lm_studio": "lmstudio",
            "local": "lmstudio",
            "chrome_ai": "chrome_builtin",
            "chrome": "chrome_builtin",
            "builtin": "chrome_builtin",
            "gemini_nano": "chrome_builtin",
        }
        return aliases.get(eng, eng)

    @classmethod
    def infer_engine_from_model(cls, model_name: str, default_engine: str = "") -> str:
        m = (model_name or "").strip().lower()
        if not m:
            return cls.normalize_engine(default_engine) if default_engine else ""
        if m.endswith(":free") or any(p in m for p in ["anthropic/", "deepseek/deepseek-chat-v3", "google/gemini-"]):
            return "openrouter"
        if any(k in m for k in ["gpt-oss", "qwen3", "qwen/qwen", "llama-3", "llama-4", "meta-llama/", "whisper", "mixtral"]):
            return "groq"
        if m.startswith("gemma-") or m.startswith("gemini-"):
            return "gemini"
        if m.startswith("deepseek-"):
            return "deepseek"
        if m.startswith("grok-"):
            return "grok"
        return cls.normalize_engine(default_engine) if default_engine else ""

    @classmethod
    def _detect_engine_from_key_prefix(cls, token: str) -> str:
        t = (token or "").strip()
        if not t:
            return ""
        if t.startswith("gsk_"):
            return "groq"
        if t.startswith("AIza"):
            return "gemini"
        if t.startswith("sk-or-"):
            return "openrouter"
        if t.startswith("xai-"):
            return "grok"
        if cls.is_web_url(t) or cls.is_local_url(t):
            return cls.detect_engine_from_url(t)
        return ""

    @classmethod
    def extract_provider_keys(cls, raw_api_key: str = "") -> Tuple[dict, str]:
        """
        単一キー/URL、または複数キー(groq=gsk_..., gemini=AIza... / 改行・カンマ区切り)を解析し
        (プロバイダ別マップ, 単一デフォルト値) を返す
        """
        raw = (raw_api_key or "").strip()
        if not raw:
            return {}, ""

        # URL単体の場合はそのまま返す
        if cls.is_web_url(raw) or cls.is_local_url(raw):
            det = cls.detect_engine_from_url(raw)
            pmap = {det: raw} if det else {}
            return pmap, raw

        parts = [cls._clean_secret_value(p) for p in re.split(r"[\r\n,;]+", raw) if cls._clean_secret_value(p)]
        if len(parts) == 1 and "=" not in parts[0]:
            single = parts[0]
            det = cls._detect_engine_from_key_prefix(single)
            pmap = {det: single} if det else {}
            return pmap, single

        pmap = {}
        for part in parts:
            if "=" in part and not part.lower().startswith(("http://", "https://")):
                k_name, k_val = part.split("=", 1)
                eng = cls.normalize_engine(k_name)
                clean_kval = cls._clean_secret_value(k_val)
                if eng and clean_kval:
                    pmap[eng] = clean_kval
            else:
                det = cls._detect_engine_from_key_prefix(part)
                if det and det not in pmap:
                    pmap[det] = part
        return pmap, ""

    @classmethod
    def get_key_or_url_for_engine(cls, engine: str, raw_api_key: str = "", primary_engine: str = "") -> str:
        eff_eng = cls.normalize_engine(engine)
        pmap, single = cls.extract_provider_keys(raw_api_key)
        if eff_eng in pmap:
            return pmap[eff_eng]
        if single:
            if cls.is_web_url(single) or cls.is_local_url(single):
                det = cls.detect_engine_from_url(single)
                if not det or det == eff_eng:
                    return single
                return ""
            det_prefix = cls._detect_engine_from_key_prefix(single)
            if det_prefix:
                return single if det_prefix == eff_eng else ""
            if not primary_engine or cls.normalize_engine(primary_engine) == eff_eng:
                return single
        return ""

    @classmethod
    def resolve_engine_and_url(cls, engine: str = "gemini", api_key_or_url: str = "") -> Tuple[str, str]:
        """エンジン指定と接続URL/APIキーから (実効エンジン名, Web起動URL) を解決"""
        raw_eng_str = (engine or "gemini").strip()
        entries = cls.parse_engine_list(raw_eng_str)
        raw_eng = entries[0][0] if entries else raw_eng_str.lower()
        ov_key = entries[0][2] if entries else ""
        eff_norm = cls.normalize_engine(raw_eng)
        val = ov_key or cls.get_key_or_url_for_engine(eff_norm, api_key_or_url, primary_engine=eff_norm)

        if cls.is_web_url(val):
            detected = cls.detect_engine_from_url(val)
            eff_eng = detected or eff_norm
            return eff_eng, val

        if cls.is_local_url(val):
            detected = cls.detect_engine_from_url(val)
            eff_eng = detected or (eff_norm if eff_norm in ("ollama", "lmstudio") else "ollama")
            return eff_eng, ""

        default_url = cls.WEB_ENGINE_URLS.get(eff_norm, "")
        return eff_norm, default_url

    @classmethod
    def should_launch_ai_window(cls, engine: str = "gemini", api_key_or_url: str = "", dedicated_flag: bool = True) -> bool:
        """エンジンや接続URLがWeb画面起動型であるか、または専用ウィンドウ設定がONの場合にTrue"""
        eff_eng, target_url = cls.resolve_engine_and_url(engine, api_key_or_url)
        if eff_eng in ("none", "off", "無効", ""):
            return False
        scoped_val = cls.get_key_or_url_for_engine(eff_eng, api_key_or_url, primary_engine=eff_eng)
        if dedicated_flag:
            return True
        if cls.is_web_url(scoped_val):
            return True
        if eff_eng == "pollinations":
            return False
        if eff_eng in cls.WEB_ONLY_ENGINES:
            return True
        if target_url and not cls.has_api_key(eff_eng, api_key_or_url):
            return True
        return False

    @staticmethod
    def _is_off_prompt_val(v: str) -> bool:
        s = (v or "").strip().lower()
        return not s or s in ("off", "none", "false", "0", "なし", "無効", "不要", "使わない")

    @classmethod
    def _resolve_post_format_pattern(cls, post_raw: str) -> str:
        raw = str(post_raw or "").strip()
        if not raw or raw == "__AUTO__":
            return raw
        if cls._is_off_prompt_val(raw):
            return ""
        chunks = [c.strip() for c in re.split(r'(?m)^\s*(?:---+|===+)\s*$', raw)]
        cands = [c for c in chunks if c and not cls._is_off_prompt_val(c)]
        if not cands:
            return ""
        return random.choice(cands) if len(cands) > 1 else cands[0]

    @staticmethod
    def _render_post_format_with_auto_fill(
        pattern: str,
        apply_tags_fn,
        default_context_block: str,
        safe_name: str,
        safe_author_id: str,
        safe_url: str,
        safe_post_body: str,
        safe_parent: str,
        raw_media: str,
        raw_profile: str,
        safe_my_acc: str,
        raw_recent_posts: str = "",
        safe_quoted: str = "",
        append_fallback_when_unmatched: bool = True,
    ) -> str:
        raw_pattern = str(pattern or "").strip()
        had_tag = any(
            t in raw_pattern
            for t in (
                "{投稿情報}", "{Xアカウント名}", "{投稿者}", "{投稿者ID}", "{投稿URL}",
                "{投稿本文}", "{元ポスト}", "{添付情報}", "{画像情報}",
                "{プロフィール情報}", "{プロフィール文章}", "{直近ポスト}", "{過去ポスト}", "{過去の投稿}", "{直近ツイート}", "{過去ツイート}",
                "{引用元ポスト}", "{引用ポスト}", "{自分のアカウント}"
            )
        )
        rendered = apply_tags_fn(raw_pattern)
        filled_untagged = False
        has_body_data = ("{投稿情報}" in raw_pattern) or ("{投稿本文}" in raw_pattern)
        has_parent_data = ("{投稿情報}" in raw_pattern) or ("{元ポスト}" in raw_pattern)
        has_recent_data = any(t in raw_pattern for t in ("{投稿情報}", "{直近ポスト}", "{過去ポスト}", "{過去の投稿}", "{直近ツイート}", "{過去ツイート}"))
        has_quoted_data = any(t in raw_pattern for t in ("{投稿情報}", "{引用元ポスト}", "{引用ポスト}", "{引用元}"))

        display_author = (
            f"@{safe_author_id}"
            if (not safe_name or safe_name.lstrip("@").lower() == safe_author_id.lower())
            else f"{safe_name} (@{safe_author_id})"
        )
        eff_media_val = raw_media.strip() if raw_media and raw_media.strip() else "なし（または取得不可）"
        eff_profile_val = raw_profile.strip() if raw_profile and raw_profile.strip() else "なし（または取得不可）"
        eff_recent_val = raw_recent_posts.strip() if raw_recent_posts and raw_recent_posts.strip() else "なし（または取得不可）"
        eff_quoted_val = safe_quoted.strip() if safe_quoted and safe_quoted.strip() else "なし"

        def _match_label_val(label_raw_str: str) -> tuple:
            label_base = re.sub(
                r'[（(][^）)]*(?:取得|任意|可能|場合|\d+件)[^）)]*[）)]\s*$',
                '',
                label_raw_str,
            ).strip()
            label_key = re.sub(r'[\s　_・/]+', '', label_base).lower()
            label_key_nono = label_key.replace("の", "")
            if label_key_nono in (
                "xアカウント名", "xアカウント", "アカウント表示名", "表示名",
                "投稿者", "投稿者名", "投稿者名前", "投稿アカウント", "アカウント名", "ユーザー名", "投稿主", "対象者", "対象アカウント", "返信者"
            ):
                return display_author, False, None
            if label_key_nono in ("投稿者id", "ユーザーid", "アカウントid", "スクリーンネーム", "対象者id", "xアカウントid"):
                return f"@{safe_author_id}", False, None
            if label_key_nono in ("投稿url", "ツイートurl", "ポストurl", "対象url", "対象投稿url", "元ポストurl", "url"):
                return safe_url, False, None
            if label_key_nono in (
                "投稿本文", "ツイート本文", "ポスト本文", "投稿内容", "ツイート内容", "ポスト内容", "本文",
                "対象投稿本文", "対象ポスト本文", "対象ツイート本文", "対象投稿内容",
                "対象者返信本文", "対象者返信内容", "対象者投稿本文", "対象者投稿内容",
                "対象返信本文", "対象返信内容", "返信本文", "返信内容", "リプライ本文", "リプライ内容"
            ):
                return f'\n"""\n{safe_post_body}\n"""', True, "body"
            if label_key_nono in (
                "元ポスト", "元ツイート", "親ポスト", "親ツイート", "会話元ポスト", "会話元ツイート",
                "元ポスト本文", "元ツイート本文", "元ポスト内容", "元ツイート内容",
                "親ポスト本文", "親ツイート本文", "親ポスト内容", "親ツイート内容"
            ):
                if safe_parent:
                    return f'\n"""\n{safe_parent}\n"""', True, "parent"
                return "なし（通常の単独投稿／対象投稿が元ポスト）", False, "parent"
            if label_key_nono in (
                "投稿画像添付情報", "画像添付情報", "添付情報", "画像情報", "投稿画像", "添付",
                "メディア情報", "投稿画像動画添付情報", "画像動画", "添付画像", "添付メディア"
            ):
                return eff_media_val, False, None
            if label_key_nono in (
                "プロフィール文章", "プロフ文章", "プロフ文", "プロフ",
                "プロフィール情報", "プロフィール", "自己紹介", "プロフィール文", "プロフィール内容",
                "対象者プロフィール", "対象者プロフィール情報", "投稿者プロフィール", "投稿者プロフィール情報",
                "相手プロフィール", "アカウントプロフィール", "bio"
            ):
                return eff_profile_val, False, None
            if label_key_nono in (
                "過去投稿", "直近ポスト", "過去ポスト", "直近ツイート", "過去ツイート", "直近投稿",
                "過去投稿10件", "過去ポスト10件", "直近ポスト10件", "直近投稿10件",
                "相手直近ポスト", "対象者直近ポスト", "投稿者直近ポスト", "タイムライン"
            ):
                if raw_recent_posts.strip():
                    return f'\n"""\n{eff_recent_val}\n"""', True, "recent"
                return eff_recent_val, False, "recent"
            if label_key_nono in ("引用元ポスト", "引用元ツイート", "引用ポスト", "引用ツイート", "引用元"):
                if safe_quoted.strip():
                    return f'\n"""\n{eff_quoted_val}\n"""', True, "quoted"
                return eff_quoted_val, False, "quoted"
            if label_key_nono in ("自分アカウント", "送信元アカウント", "使用アカウント", "自アカウント"):
                return f"@{safe_my_acc}", False, None
            return None, False, None

        def _is_target_info_header(line_s: str) -> bool:
            t = re.sub(r'^[\s・\-*＊■◆●▶▷▪▫]*(?:\d+\s*[\.．]\s*)?【?\s*', '', line_s).strip()
            t = re.sub(r'\s*】?\s*$', '', t).strip()
            return t in ("対象の投稿情報", "対象投稿情報")

        raw_lines = rendered.splitlines()
        out_lines = []
        for idx_l, line in enumerate(raw_lines):
            s = line.strip()
            if _is_target_info_header(s):
                # 直後に箇条書き項目名（Xアカウント名・プロフィール文章等）が続いている場合はヘッダのみ残し、
                # 単独行（「7. 対象の投稿情報」のみ）であれば一式を自動展開する
                has_child_labels = False
                for nxt_line in raw_lines[idx_l + 1: idx_l + 8]:
                    ns = nxt_line.strip()
                    if not ns:
                        continue
                    if re.match(r'^\d+\s*[\.．]\s*【', ns):
                        break
                    nm_pref = re.match(r'^(\s*[・\-*＊■◆●▶▷▪▫]\s*|\s*)', nxt_line)
                    npref = nm_pref.group(1) if nm_pref else ""
                    nbp = nxt_line[len(npref):].strip()
                    nm_col = re.match(r'^(.*?)[:：]\s*(.*)$', nbp)
                    nlbl = nm_col.group(1).strip() if nm_col else nbp
                    mv_chk, _, _ = _match_label_val(nlbl)
                    if mv_chk is not None:
                        has_child_labels = True
                        break
                if has_child_labels:
                    out_lines.append(line)
                else:
                    out_lines.append(default_context_block)
                    filled_untagged = True
                    has_body_data = True
                    has_parent_data = True
                    has_recent_data = True
                    has_quoted_data = True
                continue

            if (
                not s
                or len(s) > 45
                or s.startswith(("【", "#", "※", "//"))
                or re.match(r'^\d+[\.．\s、]', s)
                or any(w in s for w in ("。", "分析", "感情", "心理", "意図", "目的", "悩み", "関心", "重視", "判断", "推測", "確認"))
            ):
                out_lines.append(line)
                continue

            m_pref = re.match(r'^(\s*[・\-*＊■◆●▶▷▪▫]\s*|\s*)', line)
            prefix = m_pref.group(1) if m_pref else ""
            body_part = line[len(prefix):].strip()

            m_colon = re.match(r'^(.*?)[:：]\s*(.*)$', body_part)
            if m_colon and m_colon.group(2).strip():
                out_lines.append(line)
                continue

            label_raw = m_colon.group(1).strip() if m_colon else body_part
            matched_val, is_block_val, flag_kind = _match_label_val(label_raw)
            if flag_kind == "body":
                has_body_data = True
            elif flag_kind == "parent":
                has_parent_data = True
            elif flag_kind == "recent":
                has_recent_data = True
            elif flag_kind == "quoted":
                has_quoted_data = True

            # コロン付き見出し行（「・投稿本文:」「・過去の投稿:」等）の直後に
            # タグ展開済みの複数行本文（""" や 1. ... 等）が既に続いている場合は二重出力しない
            already_has_next_body = False
            if matched_val is not None and m_colon:
                for nxt_line in raw_lines[idx_l + 1:]:
                    ns = nxt_line.strip()
                    if not ns:
                        continue
                    if _is_target_info_header(ns) or ns.startswith("【") or re.match(r'^\d+\s*[\.．]\s*【', ns):
                        break
                    if re.match(r'^\s*[・\-*＊■◆●▶▷▪▫]', nxt_line):
                        break
                    nbp = nxt_line.strip()
                    nm_col = re.match(r'^(.*?)[:：]\s*(.*)$', nbp)
                    nlbl = nm_col.group(1).strip() if nm_col else nbp
                    if _match_label_val(nlbl)[0] is not None:
                        break
                    already_has_next_body = True
                    break

            if matched_val is not None and not already_has_next_body:
                filled_untagged = True
                clean_lbl = label_raw.rstrip(":：").strip()
                if is_block_val:
                    out_lines.append(f"{prefix}{clean_lbl}:{matched_val}")
                else:
                    out_lines.append(f"{prefix}{clean_lbl}: {matched_val}")
            else:
                out_lines.append(line)

        result = "\n".join(out_lines)
        if append_fallback_when_unmatched or had_tag or filled_untagged:
            if safe_parent and not has_parent_data:
                result += f'\n\n【元ポスト（会話の前提）】\n"""\n{safe_parent}\n"""'
            if safe_quoted and not has_quoted_data:
                result += f'\n\n【引用元ポスト】\n"""\n{safe_quoted}\n"""'
            if raw_recent_posts.strip() and not has_recent_data:
                result += f'\n\n【過去の投稿（直近最大10件）】\n"""\n{raw_recent_posts.strip()}\n"""'

        if not had_tag:
            if not filled_untagged:
                if append_fallback_when_unmatched:
                    result = f"{result}\n\n{default_context_block}".strip()
            elif not has_body_data and append_fallback_when_unmatched:
                result = f'{result}\n\n【対象の投稿本文】\n"""\n{safe_post_body}\n"""'.strip()

        return result

    @staticmethod
    def build_prompt(
        post_url: str = "",
        post_text: str = "",
        action_type: str = "reply",
        target_name: str = "",
        custom_instruction: str = "",
        parent_post_text: str = "",
        prompt_config: Optional[dict] = None,
        media_info: str = "",
        author_id: str = "",
        my_account_id: str = "",
        profile_info: str = "",
        recent_posts: Optional[list[str]] = None,
        quoted_text: str = "",
        recent_sent_messages: Optional[list[str]] = None,
    ) -> str:
        if isinstance(prompt_config, dict) and prompt_config.get("_raw_prompt_override"):
            return str(prompt_config.get("_raw_prompt_override") or "")

        act_low = (action_type or "").lower()
        is_dm_action = "dm" in act_low
        is_quote_action = (not is_dm_action) and ("quote" in act_low)
        action_label = "DM（ダイレクトメッセージ）" if is_dm_action else ("引用リツイート（感想・紹介）" if is_quote_action else "リプライ（返信）")
        safe_name = target_name if target_name else "ユーザー"
        safe_url = post_url if post_url else "なし"
        has_parent = bool(parent_post_text and parent_post_text.strip())
        safe_parent = parent_post_text.strip() if has_parent else ""

        if isinstance(prompt_config, dict):
            if not media_info:
                media_info = str(prompt_config.get("_runtime_media_info", "") or "").strip()
            if not profile_info:
                profile_info = str(prompt_config.get("_runtime_profile_info", "") or "").strip()
            if not author_id:
                author_id = str(prompt_config.get("_runtime_author_id", "") or "").strip()
            if not my_account_id:
                my_account_id = str(prompt_config.get("_runtime_my_account_id", "") or "").strip()
            if recent_posts is None and prompt_config.get("_runtime_recent_posts") is not None:
                recent_posts = list(prompt_config.get("_runtime_recent_posts") or [])
            if not quoted_text:
                quoted_text = str(prompt_config.get("_runtime_quoted_text", "") or "").strip()
            if recent_sent_messages is None and prompt_config.get("_runtime_recent_sent_messages") is not None:
                recent_sent_messages = list(prompt_config.get("_runtime_recent_sent_messages") or [])

        is_screening_cfg = bool(isinstance(prompt_config, dict) and prompt_config.get("_screening_mode"))
        recent_sent_clean: list[str] = []
        if not is_screening_cfg:
            seen_rs = set()
            for rs_item in (recent_sent_messages or []):
                rs_s = re.sub(r"\s+", " ", str(rs_item or "")).strip()
                if not rs_s:
                    continue
                if AIGenerator.detect_skip_response(rs_s)[0] or AIGenerator.detect_ai_refusal_response(rs_s)[0]:
                    continue
                if rs_s not in seen_rs:
                    seen_rs.add(rs_s)
                    recent_sent_clean.append(rs_s[:200])
                if len(recent_sent_clean) >= 12:
                    break
        sent_history_avoidance_block = ""
        if recent_sent_clean:
            hist_lines = "\n".join(f"- {s}" for s in recent_sent_clean)
            sent_history_avoidance_block = (
                "【直近の送信履歴（表現・切り口・語尾の重複回避指示）】\n"
                "以下は直近で送信・投稿済みの文面履歴です。同じ書き出し・定型表現・構成・語尾の繰り返しは必ず避け、毎回異なる切り口と自然な言い回しで作成してください：\n"
                f"{hist_lines}"
            )

        raw_media_str = media_info.strip() if media_info else ""
        raw_profile_str = profile_info.strip() if profile_info else ""
        raw_quoted_str = quoted_text.strip() if quoted_text else ""
        recent_posts_clean = [str(rp or "").strip() for rp in (recent_posts or []) if str(rp or "").strip()]
        raw_recent_block = "\n".join(f"{i}. {rp}" for i, rp in enumerate(recent_posts_clean, 1)) if recent_posts_clean else ""
        safe_media = raw_media_str if raw_media_str else "なし"
        safe_profile = raw_profile_str if raw_profile_str else "なし"
        safe_quoted = raw_quoted_str if raw_quoted_str else "なし"
        safe_recent = raw_recent_block if raw_recent_block else "なし"
        safe_author_id = (author_id or safe_name).lstrip("@").strip() or "ユーザー"
        safe_my_acc = my_account_id.lstrip("@").strip() or "未設定"
        display_author = (
            f"@{safe_author_id}"
            if (not safe_name or safe_name.lstrip("@").lower() == safe_author_id.lower())
            else f"{safe_name} (@{safe_author_id})"
        )

        extra_ctx_lines = ""
        if raw_media_str:
            extra_ctx_lines += f"\n・投稿画像・添付情報: {raw_media_str}"

        quoted_ctx_block = f'\n\n【引用元ポスト】\n"""\n{raw_quoted_str}\n"""' if raw_quoted_str else ""
        recent_ctx_block = (
            f'\n\n【過去の投稿（直近{len(recent_posts_clean)}件 / 最大10件）】\n"""\n{raw_recent_block}\n"""'
            if raw_recent_block
            else "\n\n・過去の投稿: なし（または取得不可）"
        )

        if has_parent:
            safe_post_body = post_text.strip() if post_text and post_text.strip() else "（返信本文取得不可・元ポストや対象者に合わせて自然な共感メッセージを作成）"
            default_context_block = f"""【対象の投稿情報（やり取り・返信への反応）】
・Xアカウント名: {display_author}
・投稿URL: {safe_url}
・プロフィール文章: {safe_profile}{extra_ctx_lines}

【元ポスト（会話の前提）】
\"\"\"
{safe_parent}
\"\"\"

【対象者の返信内容】
\"\"\"
{safe_post_body}
\"\"\"{quoted_ctx_block}{recent_ctx_block}"""
            context_note = f"\n※【元ポスト（会話の前提）】と【対象者の返信内容】の両方の文脈を踏まえ、対象者（@{safe_name}）の返信内容に沿った自然な{action_label}を作成してください。"
        else:
            safe_post_body = post_text.strip() if post_text and post_text.strip() else "（投稿本文取得不可・投稿者名や文脈に合わせて自然な応援/共感メッセージを作成）"
            default_context_block = f"""【対象の投稿情報】
・Xアカウント名: {display_author}
・投稿URL: {safe_url}
・プロフィール文章: {safe_profile}{extra_ctx_lines}
・投稿本文:
\"\"\"
{safe_post_body}
\"\"\"{quoted_ctx_block}{recent_ctx_block}"""
            context_note = ""

        def _apply_tags(tmpl: str) -> str:
            out = (tmpl or "").replace("{アクション}", action_label)
            out = out.replace("{投稿情報}", default_context_block)
            out = out.replace("{Xアカウント名}", display_author)
            out = out.replace("{投稿者ID}", safe_author_id)
            out = out.replace("{投稿者}", safe_name)
            out = out.replace("{投稿URL}", safe_url)
            out = out.replace("{投稿本文}", safe_post_body)
            out = out.replace("{添付情報}", safe_media)
            out = out.replace("{画像情報}", safe_media)
            out = out.replace("{プロフィール文章}", safe_profile)
            out = out.replace("{プロフィール情報}", safe_profile)
            out = out.replace("{過去の投稿}", safe_recent)
            out = out.replace("{直近ポスト}", safe_recent)
            out = out.replace("{過去ポスト}", safe_recent)
            out = out.replace("{直近ツイート}", safe_recent)
            out = out.replace("{過去ツイート}", safe_recent)
            out = out.replace("{引用元ポスト}", safe_quoted)
            out = out.replace("{引用ポスト}", safe_quoted)
            out = out.replace("{引用元}", safe_quoted)
            out = out.replace("{自分のアカウント}", safe_my_acc)
            out = out.replace("{元ポスト}", safe_parent if safe_parent else "なし")
            return out

        internal_selection_body = (
            "設定された役割・目的・キャラ・知識DB（投稿と関係ある要素のみ）・指示に沿った切り口を内部で3パターン（共感・補足・視点の共有など）検討し、"
            f"対象の投稿に最も自然で噛み合っている1つだけを選んでください。\n"
            f"※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つの{action_label}本文のみを出力してください。"
        )
        selection_title = (
            "DM作成方針・自動選定"
            if is_dm_action
            else ("引用リツイート作成方針・自動選定" if is_quote_action else "リプライ作成方針・自動選定")
        )
        internal_selection_rule = f"【{selection_title}】\n{internal_selection_body}"

        _is_off_val = AIGenerator._is_off_prompt_val

        def _strip_heading_prefix(text_val: str, heading_prefixes: tuple[str, ...]) -> str:
            s = (text_val or "").strip()
            if not s:
                return ""
            lines = s.splitlines()
            first = lines[0].strip()
            m = re.match(r"^(?:\d+\s*[\.．]\s*)?【([^】]+)】\s*(.*)$", first)
            if m:
                inner_h = m.group(1).strip()
                rest_first = m.group(2).strip()
                if any(inner_h == hp or inner_h.startswith(hp) for hp in heading_prefixes):
                    rem_lines = ([rest_first] if rest_first else []) + lines[1:]
                    return "\n".join(rem_lines).strip()
            return s

        if isinstance(prompt_config, dict) and any(
            k in prompt_config
            for k in (
                "free_prompt", "intro", "role", "purpose", "target_criteria", "cta",
                "character", "knowledge_db", "tone_style", "post_format", "no_send_condition",
                "instruction", "examples", "selection_rule", "ng_rules", "output_rule", "field_order"
            )
        ):
            output_parts: list[str] = []
            numbered_idx = 0

            def _add_sec(title: str, body: str, aliases: tuple[str, ...]):
                nonlocal numbered_idx
                cleaned_body = _strip_heading_prefix(body, (title,) + aliases)
                if cleaned_body:
                    numbered_idx += 1
                    output_parts.append(f"{numbered_idx}.【{title}】\n{cleaned_body}")

            if is_dm_action:
                action_intro = f"以下の対象者・投稿情報に対して、魅力的な{action_label}のメッセージを作成してください。"
            elif is_quote_action:
                action_intro = f"以下の投稿を引用し、フォロワーや閲覧者にとって価値のある{action_label}のメッセージを作成してください。"
            else:
                action_intro = f"以下の投稿に対して、魅力的な{action_label}のメッセージを作成してください。"

            intro_raw = str(prompt_config.get("intro", "__AUTO__") if "intro" in prompt_config else "__AUTO__").strip()
            role_raw = str(prompt_config.get("role", "") or "").strip()
            if _is_off_val(role_raw):
                role_raw = ""
            char_raw = str(prompt_config.get("character", "") or "").strip()
            if _is_off_val(char_raw):
                char_raw = ""

            if "_resolved_post_format" in prompt_config:
                chosen_post = str(prompt_config.get("_resolved_post_format") or "").strip()
            else:
                post_raw = str(prompt_config.get("post_format", "__AUTO__") if "post_format" in prompt_config else "__AUTO__").strip()
                chosen_post = AIGenerator._resolve_post_format_pattern(post_raw)

            default_field_order = [
                "free_prompt",
                "intro",
                "role",
                "purpose",
                "target_criteria",
                "character",
                "knowledge_db",
                "post_format",
                "no_send_condition",
                "instruction",
                "selection_rule",
                "cta",
                "tone_style",
                "ng_rules",
                "output_rule",
            ]
            raw_field_order = prompt_config.get("field_order")
            order_list: list[str] = []
            if isinstance(raw_field_order, (list, tuple)):
                for fk in raw_field_order:
                    fk_s = str(fk or "").strip()
                    if fk_s in default_field_order and fk_s not in order_list:
                        order_list.append(fk_s)
            for fk_def in default_field_order:
                if fk_def not in order_list:
                    order_list.append(fk_def)

            for field_key in order_list:
                if field_key == "free_prompt":
                    fp_raw = str(prompt_config.get("free_prompt", "") or "").strip()
                    if fp_raw and not _is_off_val(fp_raw):
                        fp_txt = _apply_tags(fp_raw).strip()
                        has_fp_target_trigger = (
                            ("対象の投稿情報" in fp_raw)
                            or ("対象投稿情報" in fp_raw)
                            or any(
                                lbl in fp_raw
                                for lbl in (
                                    "Xアカウント名", "プロフィール文章", "過去の投稿",
                                    "過去投稿", "直近ポスト", "過去ポスト", "投稿本文",
                                )
                            )
                        )
                        if fp_txt and has_fp_target_trigger:
                            # free_prompt内に「7. 対象の投稿情報」や「・Xアカウント名 / ・プロフィール文章 / ・投稿本文 / ・過去の投稿」が含まれる場合のみ自動差し込み
                            # （普通の文章だけの場合は余計なブロックを末尾に足さないよう、ラベル一致行および単独「対象の投稿情報」行のみ展開）
                            fp_expanded = AIGenerator._render_post_format_with_auto_fill(
                                pattern=fp_raw,
                                apply_tags_fn=_apply_tags,
                                default_context_block=default_context_block,
                                safe_name=safe_name,
                                safe_author_id=safe_author_id,
                                safe_url=safe_url,
                                safe_post_body=safe_post_body,
                                safe_parent=safe_parent,
                                raw_media=raw_media_str,
                                raw_profile=raw_profile_str,
                                safe_my_acc=safe_my_acc,
                                raw_recent_posts=raw_recent_block,
                                safe_quoted=raw_quoted_str,
                                append_fallback_when_unmatched=False,
                            )
                            # もし_render_post_format_with_auto_fillが末尾に自動でdefault_context_blockを足さずに、
                            # かつfree_prompt内にサブ項目がない単独の箇条書き等のみだった場合だけガード
                            if fp_expanded:
                                fp_txt = fp_expanded
                        if fp_txt:
                            if numbered_idx == 0:
                                output_parts.append(fp_txt)
                            else:
                                numbered_idx += 1
                                fp_lines = fp_txt.splitlines()
                                first_fp = fp_lines[0].strip()
                                if first_fp.startswith("【"):
                                    output_parts.append(f"{numbered_idx}.{fp_txt}")
                                elif len(fp_lines) > 1:
                                    rest_fp = "\n".join(fp_lines[1:]).rstrip()
                                    output_parts.append(f"{numbered_idx}.【{first_fp}】\n{rest_fp}")
                                else:
                                    output_parts.append(f"{numbered_idx}.【{first_fp}】")

                elif field_key == "intro":
                    if intro_raw == "__AUTO__":
                        has_task_in_role = bool(role_raw and ("{アクション}" in role_raw or "作成してください" in role_raw or "リプライ" in role_raw or "引用" in role_raw or "dm" in role_raw.lower()))
                        has_task_in_char = bool(not role_raw and char_raw and ("{アクション}" in char_raw or "作成してください" in char_raw))
                        if not has_task_in_role and not has_task_in_char:
                            _add_sec("導入文", action_intro, ("導入", "冒頭文", "基本依頼文"))
                    elif not _is_off_val(intro_raw):
                        _add_sec("導入文", _apply_tags(intro_raw), ("導入", "冒頭文", "基本依頼文"))

                elif field_key == "role":
                    if role_raw:
                        _add_sec("あなたの役割", _apply_tags(role_raw), ("役割",))

                elif field_key == "purpose":
                    purpose_raw = str(prompt_config.get("purpose", "") or "").strip()
                    if not _is_off_val(purpose_raw):
                        purpose_heading = "DMの目的" if is_dm_action else ("引用リツイートの目的" if is_quote_action else "リプライの目的")
                        _add_sec(
                            purpose_heading,
                            _apply_tags(purpose_raw),
                            ("DMの目的", "ダイレクトメッセージの目的", "引用リツイートの目的", "引用の目的", "リプライの目的", "目的"),
                        )

                elif field_key == "target_criteria":
                    tc_raw = str(prompt_config.get("target_criteria", "") or "").strip()
                    if not _is_off_val(tc_raw):
                        tc_heading = (
                            "ターゲット・送信対象の選定基準"
                            if is_dm_action
                            else ("ターゲット・引用対象の選定基準" if is_quote_action else "ターゲット・返信対象の選定基準")
                        )
                        _add_sec(
                            tc_heading,
                            _apply_tags(tc_raw),
                            ("ターゲット・送信対象の選定基準", "ターゲット・返信対象の選定基準", "ターゲット・引用対象の選定基準", "ターゲット選定基準", "選定基準"),
                        )

                elif field_key == "character":
                    if char_raw:
                        _add_sec("キャラ設定・発信スタンス", _apply_tags(char_raw), ("キャラ設定", "キャラ", "役割"))

                elif field_key == "knowledge_db":
                    knowledge_raw = str(prompt_config.get("knowledge_db", "") or "").strip()
                    if not _is_off_val(knowledge_raw):
                        _add_sec(
                            "アカウント知識DB・情報の取り扱いルール",
                            _apply_tags(knowledge_raw),
                            (
                                "アカウント知識DB・DB、情報の取り扱いルール",
                                "アカウント知識DB・情報の取り扱いルール",
                                "アカウント知識DB",
                                "アカウント知識",
                                "知識DB",
                                "知識",
                                "店舗の前提知識",
                                "参照情報",
                                "前提知識",
                                "背景知識",
                                "店舗プロフィール",
                            ),
                        )

                elif field_key == "post_format":
                    if chosen_post == "__AUTO__":
                        _add_sec("対象の投稿情報", default_context_block, ("対象の投稿情報", "投稿情報", "対象投稿", "取得情報", "相手の投稿"))
                    elif chosen_post and not _is_off_val(chosen_post):
                        rendered_post = AIGenerator._render_post_format_with_auto_fill(
                            pattern=chosen_post,
                            apply_tags_fn=_apply_tags,
                            default_context_block=default_context_block,
                            safe_name=safe_name,
                            safe_author_id=safe_author_id,
                            safe_url=safe_url,
                            safe_post_body=safe_post_body,
                            safe_parent=safe_parent,
                            raw_media=raw_media_str,
                            raw_profile=raw_profile_str,
                            safe_my_acc=safe_my_acc,
                            raw_recent_posts=raw_recent_block,
                            safe_quoted=raw_quoted_str,
                        )
                        _add_sec("対象の投稿情報", rendered_post, ("対象の投稿情報", "投稿情報", "対象投稿", "取得情報", "相手の投稿"))

                elif field_key == "no_send_condition":
                    nsc_raw = str(prompt_config.get("no_send_condition", "") or "").strip()
                    if not _is_off_val(nsc_raw):
                        _add_sec(
                            "送信しない条件（送信判定）",
                            _apply_tags(nsc_raw),
                            ("送信しない条件（送信判定）", "送信しない条件", "送信判定", "見送り条件"),
                        )

                elif field_key == "instruction":
                    has_ai_sheet = bool(prompt_config.get("has_sheet"))
                    instr_raw = str(prompt_config.get("instruction", "") or "").strip()
                    if _is_off_val(instr_raw):
                        instr_raw = ""
                    if not has_ai_sheet and not instr_raw and custom_instruction:
                        instr_raw = str(custom_instruction).strip()
                    instr_heading = (
                        "対象者の状況・心理分析"
                        if is_dm_action
                        else ("引用元の分析・意図の把握" if is_quote_action else "対象者の投稿内容・意図の分析")
                    )
                    if instr_raw:
                        rendered_instr = _apply_tags(instr_raw) + context_note
                        _add_sec(
                            instr_heading,
                            rendered_instr,
                            ("対象者の状況・心理分析", "対象者の投稿内容・意図の分析", "引用元の分析・意図の把握", "DM元の分析", "リプライ元の分析", "引用元の分析", "分析・文章作成指示", "指示", "プロンプト"),
                        )
                    elif context_note.strip() and bool(chosen_post):
                        _add_sec(instr_heading, context_note.strip(), (instr_heading,))

                    examples_raw = str(prompt_config.get("examples", "") or "").strip()
                    if not _is_off_val(examples_raw):
                        _add_sec("お手本サンプル（参考例）", _apply_tags(examples_raw), ("お手本", "サンプル", "参考例"))

                elif field_key == "selection_rule":
                    sel_raw = str(prompt_config.get("selection_rule", "__AUTO__") if "selection_rule" in prompt_config else "__AUTO__").strip()
                    if sel_raw == "__AUTO__":
                        _add_sec(selection_title, internal_selection_body, ("作成方針", "自動選定", "選定方針"))
                    elif not _is_off_val(sel_raw):
                        _add_sec(
                            selection_title,
                            _apply_tags(sel_raw),
                            ("DM作成方針・自動選定", "リプライ作成方針・自動選定", "引用リツイート作成方針・自動選定", "作成方針", "自動選定", "選定方針"),
                        )

                elif field_key == "cta":
                    cta_raw = str(prompt_config.get("cta", "") or "").strip()
                    if not _is_off_val(cta_raw):
                        _add_sec("CTA（行動喚起）", _apply_tags(cta_raw), ("具体的なCTA（行動喚起）", "具体的なCTA", "CTA", "行動喚起"))

                elif field_key == "tone_style":
                    tone_raw = str(prompt_config.get("tone_style", "") or "").strip()
                    if not _is_off_val(tone_raw):
                        _add_sec("口調・文体ルール", _apply_tags(tone_raw), ("口調", "文体"))

                elif field_key == "ng_rules":
                    ng_raw = str(prompt_config.get("ng_rules", "") or "").strip()
                    if not _is_off_val(ng_raw):
                        ng_heading = "NGルール" if ("no_send_condition" in prompt_config or not is_dm_action) else "NGルール・送信しない条件"
                        _add_sec(ng_heading, _apply_tags(ng_raw), ("NGルール・送信しない条件", "NGルール", "NG"))

                elif field_key == "output_rule":
                    rule_raw = str(prompt_config.get("output_rule", "") or "").strip()
                    if not _is_off_val(rule_raw):
                        _add_sec("出力ルール", _apply_tags(rule_raw), ("出力ルール", "出力"))

            if output_parts:
                if sent_history_avoidance_block:
                    output_parts.append(sent_history_avoidance_block)
                return "\n\n\n\n".join(output_parts)

        has_custom = bool(custom_instruction and custom_instruction.strip())
        instruction = custom_instruction.strip() if has_custom else (
            "相手の投稿・状況に寄り添い、丁寧で警戒心を与えない自然なDM（2〜4文程度）を作成してください。\n"
            "ハッシュタグ（#）、強い営業感、テンプレートのような定型文は避けてください。"
            if is_dm_action else
            "投稿者のポスト内容に深く共感し、親しみやすく丁寧な日本語の1〜2文で自然な会話口調を作成してください。\n"
            "ハッシュタグ（#）、絵文字の過剰使用、不自然な敬語、宣伝的な表現は避けてください。"
        )

        if has_custom:
            intro_line = f"以下の【設定・指示】と【対象の投稿情報】を踏まえ、最も自然で魅力的なX(Twitter)の{action_label}を1つだけ作成してください。"
            instr_heading = "対象者の状況・心理分析" if is_dm_action else ("引用元の分析・意図の把握" if is_quote_action else "対象者の投稿内容・意図の分析")
            length_rule = "・250文字以内目安（文字数条件がある場合はその範囲を優先）" if is_dm_action else "・140文字以内（文字数条件がある場合はその範囲を優先しつつ最大140文字以内）"
        else:
            intro_line = (
                "あなたはX(Twitter)の親しみやすく礼儀正しいユーザーです。\n"
                f"以下の投稿に対して、魅力的な{action_label}のメッセージを1つだけ作成してください。"
            )
            instr_heading = "対象者の状況・心理分析" if is_dm_action else ("引用元の分析・意図の把握" if is_quote_action else "対象者の投稿内容・意図の分析")
            length_rule = "・2〜4文（250文字以内目安）で自然な日本語にすること" if is_dm_action else "・1〜2行（140文字以内）で自然な日本語にすること"

        output_target_line = "・実際にXのDMへ送信する本文のみを1つ返してください。" if is_dm_action else "・実際にXへ投稿する本文のみを1つ返してください。"
        forbidden_hdr_sample = "「【DM案】」「件名:」「了解しました」" if is_dm_action else "「【返信案】」「返信案:」「了解しました」"
        ctx_body_only = _strip_heading_prefix(default_context_block, ("対象の投稿情報",))

        legacy_sections = [
            f"1.【導入文】\n{intro_line}",
            f"2.【対象の投稿情報】\n{ctx_body_only}",
            f"3.【{instr_heading}】\n{instruction}{context_note}",
            f"4.【{selection_title}】\n{internal_selection_body}",
            f"5.【出力ルール】\n{output_target_line}\n・{forbidden_hdr_sample}等の見出し・挨拶・前置き・引用符（「」\"\")・文字数メモ・補足説明は一切出力しないでください。\n{length_rule}",
        ]
        if sent_history_avoidance_block:
            legacy_sections.append(sent_history_avoidance_block)
        return "\n\n\n\n".join(legacy_sections)

    @classmethod
    def has_api_key(cls, engine: str, api_key: str = "") -> bool:
        entries = cls.parse_engine_list(engine)
        eff_eng = entries[0][0] if entries else cls.normalize_engine(engine)
        ov_key = entries[0][2] if entries else ""
        key = ov_key or cls.get_key_or_url_for_engine(eff_eng, api_key, primary_engine=eff_eng)
        if eff_eng in ["ollama", "lmstudio"] or cls.is_local_url(key):
            return True
        # http(s):// で始まるWebチャットURLはAPIキーではなくWebウィンドウ接続先として扱う
        if cls.is_web_url(key):
            return False
        if eff_eng in cls.WEB_ONLY_ENGINES or eff_eng in ["pollinations", "chrome_builtin", "none", "off", "無効", ""]:
            return False
        if key:
            return True
        if eff_eng == "gemini":
            return bool(os.environ.get("GEMINI_API_KEY", "").strip())
        if eff_eng == "groq":
            return bool(os.environ.get("GROQ_API_KEY", "").strip())
        if eff_eng == "openrouter":
            return bool(os.environ.get("OPENROUTER_API_KEY", "").strip())
        if eff_eng == "grok":
            return bool(os.environ.get("XAI_API_KEY", "").strip())
        if eff_eng == "deepseek":
            return bool(os.environ.get("DEEPSEEK_API_KEY", "").strip())
        return False

    @classmethod
    def is_local_llm_running(cls, engine: str, raw_api_key: str = "", timeout: float = 0.6) -> bool:
        """Ollama / LM Studio がローカルで実際に起動中かHTTP疎通確認する"""
        eff_eng = cls.normalize_engine(engine)
        if eff_eng not in ("ollama", "lmstudio"):
            return False
        scoped = cls.get_key_or_url_for_engine(eff_eng, raw_api_key, primary_engine=eff_eng)
        if eff_eng == "ollama":
            base = (scoped if cls.is_local_url(scoped) else "http://localhost:11434").rstrip("/")
            probe_url = f"{base}/api/tags"
        else:
            base = (scoped if cls.is_local_url(scoped) else "http://localhost:1234").rstrip("/")
            probe_url = f"{base}/v1/models"
        try:
            req = urllib.request.Request(probe_url, headers={"Accept": "application/json"})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return 200 <= getattr(resp, "status", 200) < 400
        except Exception:
            return False

    @classmethod
    def is_chrome_builtin_available(cls, page=None) -> bool:
        """開いているChromeページで Chrome内蔵AI (window.ai / LanguageModel) が利用可能か確認する"""
        cand_pages = []
        if page is not None:
            cand_pages.append(page)
        try:
            st = AIDedicatedWindowManager._get_state()
            if getattr(st, "ai_page", None) is not None:
                cand_pages.append(st.ai_page)
            if getattr(st, "ai_context", None) is not None:
                cand_pages.extend(list(st.ai_context.pages or []))
        except Exception:
            pass
        for p in cand_pages:
            try:
                if p is None or p.is_closed():
                    continue
                ok = p.evaluate(
                    """async () => {
                        try {
                            const ai = window.ai || (window.chrome && window.chrome.ai);
                            if (ai && ai.languageModel) {
                                const cap = await ai.languageModel.capabilities();
                                return cap && cap.available !== 'no';
                            }
                            if (window.LanguageModel) {
                                const av = window.LanguageModel.availability ? await window.LanguageModel.availability() : 'available';
                                return av !== 'unavailable' && av !== 'no';
                            }
                        } catch (e) {}
                        return false;
                    }"""
                )
                if ok:
                    return True
            except Exception:
                continue
        return False

    @classmethod
    def generate_comment(
        cls,
        engine: str = "gemini",
        post_url: str = "",
        post_text: str = "",
        action_type: str = "reply",
        target_name: str = "",
        api_key: str = "",
        custom_prompt: str = "",
        page = None,
        use_dedicated_window: bool = False,
        parent_post_text: str = "",
        prompt_config: Optional[dict] = None,
        model_name: str = ""
    ) -> Tuple[bool, str]:
        """
        指定されたAIエンジンを使用して返信・引用文章を生成
        戻り値: (成功フラグ: bool, 生成テキストまたはエラーメッセージ: str)
        """
        eff_eng, _ = cls.resolve_engine_and_url(engine, api_key)
        if eff_eng in ["none", "off", "無効", ""]:
            return False, "AIエンジンが未指定または無効です"

        scoped_key = cls.get_key_or_url_for_engine(eff_eng, api_key, primary_engine=eff_eng)
        prompt = cls.build_prompt(
            post_url,
            post_text,
            action_type,
            target_name,
            custom_prompt,
            parent_post_text=parent_post_text,
            prompt_config=prompt_config,
        )

        try:
            # 1. Google Gemini API (推奨)
            if eff_eng == "gemini":
                key = ("" if cls.is_web_url(scoped_key) else (scoped_key or "").strip()) or os.environ.get("GEMINI_API_KEY", "").strip()
                if not key and page is not None:
                    try:
                        text = cls._call_chrome_builtin(page, prompt)
                        return cls._finalize_api_text(text, prompt_text=prompt)
                    except Exception:
                        pass
                text = cls._call_gemini(prompt, key, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 2. Groq Cloud (超高速推論)
            elif eff_eng == "groq":
                text = cls._call_groq(prompt, scoped_key, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 3. OpenRouter (各種LLM集約)
            elif eff_eng == "openrouter":
                text = cls._call_openrouter(prompt, scoped_key, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 4. Ollama (ローカルLLM)
            elif eff_eng == "ollama":
                endpoint = scoped_key if cls.is_local_url(scoped_key) else "http://localhost:11434"
                text = cls._call_ollama(prompt, endpoint, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 5. Chrome 内蔵 AI (Gemini Nano / window.ai)
            elif eff_eng == "chrome_builtin":
                if page is not None:
                    text = cls._call_chrome_builtin(page, prompt)
                    return cls._finalize_api_text(text, prompt_text=prompt)
                else:
                    return False, "Chrome内蔵AIの実行にはブラウザページが必要です"

            # 6. xAI Grok API
            elif eff_eng == "grok":
                key = "" if cls.is_web_url(scoped_key) else scoped_key
                text = cls._call_grok(prompt, key, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 7. DeepSeek API
            elif eff_eng == "deepseek":
                key = "" if cls.is_web_url(scoped_key) else scoped_key
                text = cls._call_deepseek(prompt, key, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 8. LM Studio (ローカル)
            elif eff_eng == "lmstudio":
                endpoint = scoped_key if cls.is_local_url(scoped_key) else "http://localhost:1234"
                text = cls._call_lmstudio(prompt, endpoint, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 9. Pollinations.ai (APIキー/ログイン不要テキスト生成)
            elif eff_eng == "pollinations":
                text = cls._call_pollinations(prompt, model_name=model_name)
                return cls._finalize_api_text(text, prompt_text=prompt)

            # 10. Webチャット専用エンジン (Duck.ai / Venice / PLAI / DeepAI / Copilot / ChatGPT / Claude / Perplexity / Qwen / Mistral 等)
            elif eff_eng in cls.WEB_ONLY_ENGINES or cls.is_web_url(scoped_key):
                return False, f"Webブラウザ連携エンジン ({eff_eng}) は「AI専用ウィンドウ連携=1」で自動実行されます"

            else:
                return False, f"未対応のAIエンジンです: {engine}"

        except Exception as e:
            err_msg = str(e)
            return False, f"AI生成エラー ({eff_eng}): {err_msg}"

    @classmethod
    def parse_fallback_specs(cls, fallback_spec: str, default_engine: str = "") -> list[Tuple[str, str, str]]:
        """
        カンマ/改行/矢印(→, ->)区切りのフォールバック候補文字列を
        [(engine, model_name, key_or_url_override), ...] のリストにパース
        """
        raw = (fallback_spec or "").strip()
        if not raw:
            return []
        low_raw = raw.lower()
        if low_raw in ["none", "off", "無効", "なし", "停止", "固定", "しない", "false", "0", "auto", "自動"]:
            return []

        tokens = [t.strip() for t in re.split(r"[,、\r\n→>]+|->", raw) if t.strip()]
        parsed = []
        for tok in tokens:
            if tok.lower() in ["none", "off", "無効", "なし", "定型", "テンプレート"]:
                continue
            key_ov = ""
            item = tok
            if "|" in tok:
                item, key_ov = [x.strip() for x in tok.split("|", 1)]

            if cls.is_web_url(item) or cls.is_local_url(item):
                det = cls.detect_engine_from_url(item) or cls.normalize_engine(default_engine or "duckai")
                parsed.append((det, "", key_ov or item))
                continue

            low_item = item.lower()
            known_engine_tokens = {
                "gemini", "gemini_api", "google", "gemni", "gemma",
                "chatgpt", "openai", "gpt",
                "claude", "anthropic",
                "grok", "xai",
                "deepseek",
                "duckai", "duck", "duckduckgo",
                "venice", "venice_ai",
                "plai", "plai_chat", "plaichat",
                "deepai", "deep_ai",
                "talkai", "talk_ai",
                "pollinations", "pollinations_ai", "pollinationsai",
                "qwen", "qwen_web",
                "mistral", "lechat",
                "perplexity",
                "copilot", "bing",
                "groq", "groq_cloud", "groc",
                "openrouter", "open_router",
                "ollama", "local_ollama",
                "lmstudio", "lm_studio", "local",
                "chrome_builtin", "chrome_ai", "chrome", "builtin", "gemini_nano",
            }
            if low_item in known_engine_tokens:
                eng = cls.normalize_engine(item)
                parsed.append((eng, "", key_ov))
                continue

            if ":" in item:
                left, right = [x.strip() for x in item.split(":", 1)]
                if right.lower() != "free" and "/" not in left:
                    eng = cls.normalize_engine(left)
                    parsed.append((eng, right, key_ov))
                    continue

            # モデルIDらしき記法ならエンジンを自動推測
            if "/" in item or any(low_item.startswith(pfx) for pfx in ["gemma-", "gemini-", "llama-", "deepseek-", "grok-", "qwen-", "qwen3", "gpt-oss"]):
                inferred = cls.infer_engine_from_model(item, default_engine=default_engine or "groq")
                parsed.append((inferred, item, key_ov))
            else:
                eng = cls.normalize_engine(item)
                parsed.append((eng, "", key_ov))
        return parsed

    @classmethod
    def parse_engine_list(cls, engine_spec: str = "duckai", primary_model: str = "") -> list[Tuple[str, str, str]]:
        """
        AIエンジン欄（単体またはカンマ/矢印区切り複数指定）を [(engine, model_name, key_or_url), ...] にパース。
        AIモデル名(primary_model)が指定されている場合は適合する最初のエンジンへ割り当てる。
        """
        raw = (engine_spec or "").strip()
        pm = (primary_model or "").strip()
        if not raw:
            return [("duckai", pm, "")]
        if raw.lower() in ["none", "off", "無効", "なし", "停止", "しない", "false", "0"]:
            return [("off", "", "")]

        parsed = cls.parse_fallback_specs(raw, default_engine="")
        if not parsed:
            return [(cls.normalize_engine(raw), pm, "")]

        if pm:
            inferred = cls.infer_engine_from_model(pm)
            assigned = False
            updated = []
            for idx, (e, m, ov) in enumerate(parsed):
                eff_e = cls.normalize_engine(e)
                if not m and not assigned:
                    if not inferred or inferred == eff_e:
                        m = pm
                        assigned = True
                updated.append((eff_e, m, ov))
            return updated

        return [(cls.normalize_engine(e), m, ov) for e, m, ov in parsed]

    @classmethod
    def build_fallback_chain(
        cls,
        primary_engine: str,
        primary_model: str = "",
        raw_api_key: str = "",
        fallback_spec: str = "",
        allow_web_fallback: bool = True,
        page=None,
    ) -> list[Tuple[str, str, str]]:
        """
        プライマリ失敗時に順に試行する [(engine, model_name, effective_key_or_url), ...] を構築
        - primary_engine にカンマ区切りで複数指定がある場合は2番目以降を最優先で順に追加
        - gemini に API キー設定時は API エラー時に AI 専用 Window の Web 版へ自動フォールバック
        - fallback_spec が 'off'/'none'/'無効' なら追加候補は積まない（gemini API->Web 同一エンジン切替のみ許可）
        - fallback_spec が明示されていればその順序を続いて追加
        - fallback_spec が空欄(またはauto)なら以下の①→②順で自動構築:
          ① ログイン・API不要グループ（常時候補 7種）:
             duckai -> gemini -> venice -> plai -> deepai -> copilot -> pollinations
          ② その他（APIキー設定済み / ローカル起動中 / 開いているタブのみ対象・13種）:
             groq -> gemini -> chatgpt -> grok -> claude -> perplexity -> deepseek -> qwen -> mistral -> openrouter -> ollama -> lmstudio -> chrome_builtin
        """
        eng_entries = cls.parse_engine_list(primary_engine, primary_model=primary_model)
        prim_spec_eng, prim_mod, prim_ov = eng_entries[0]
        prim_key = prim_ov or raw_api_key
        prim_eng, _ = cls.resolve_engine_and_url(prim_spec_eng, prim_key)

        def _resolve_key(cand_eng: str, cand_ov: str) -> str:
            if cand_ov:
                return cand_ov
            return cls.get_key_or_url_for_engine(cand_eng, raw_api_key, primary_engine=prim_eng)

        prim_resolved_key = _resolve_key(prim_eng, prim_ov)
        if prim_eng == "pollinations":
            prim_mode = "web" if cls.is_web_url(prim_resolved_key) else "api"
        elif cls.is_web_url(prim_resolved_key) or prim_eng in cls.WEB_ONLY_ENGINES or not cls.has_api_key(prim_eng, prim_resolved_key):
            prim_mode = "web"
        else:
            prim_mode = "api"

        seen = {(prim_eng, prim_mod, prim_mode)}
        chain: list[Tuple[str, str, str]] = []

        def _append_unique(cand_eng: str, cand_mod: str, cand_ov: str = "", force_mode: str = ""):
            e = cls.normalize_engine(cand_eng)
            if not e or e in ["none", "off", "無効"]:
                return
            m = (cand_mod or "").strip()
            k = _resolve_key(e, cand_ov)
            if force_mode:
                mode = force_mode
            elif e == "pollinations":
                mode = "web" if cls.is_web_url(k) else "api"
            elif cls.is_web_url(k) or e in cls.WEB_ONLY_ENGINES or not cls.has_api_key(e, k):
                mode = "web"
            else:
                mode = "api"
            key_sig = (e, m, mode)
            if key_sig in seen:
                return
            seen.add(key_sig)
            chain.append((e, m, k))

        # 0. AIエンジン欄に2番目以降の指定があれば最優先で順番に追加
        for e, m, ov in eng_entries[1:]:
            _append_unique(e, m, ov)

        raw_fb = (fallback_spec or "").strip()
        if raw_fb.lower() in ["none", "off", "無効", "なし", "停止", "固定", "しない", "false", "0"]:
            if prim_eng == "gemini" and prim_mode == "api" and allow_web_fallback:
                _append_unique("gemini", "", "https://gemini.google.com/app", force_mode="web")
            return chain

        if raw_fb.lower() not in ("auto", "自動"):
            explicit = cls.parse_fallback_specs(raw_fb, default_engine=prim_eng)
            if explicit:
                for e, m, ov in explicit:
                    _append_unique(e, m, ov)
                return chain

        # gemini にAPIキー設定時は、APIエラー時にも AI専用WindowのWeb版へ自動フォールバックする
        if prim_eng == "gemini" and prim_mode == "api":
            if cls.has_api_key("gemini", raw_api_key):
                for gm in ["gemini-2.5-flash", "gemma-3-27b-it", "gemma-4-26b-a4b-it", "gemini-2.5-flash-lite"]:
                    _append_unique("gemini", gm, force_mode="api")
            if allow_web_fallback:
                _append_unique("gemini", "", "https://gemini.google.com/app", force_mode="web")

        # --- ① ログイン・API不要グループ（常時候補 7種） ---
        # duckai -> gemini -> venice -> plai -> deepai -> copilot -> pollinations
        for g1_eng in cls.GROUP1_NO_AUTH_ENGINES:
            if g1_eng == "pollinations":
                _append_unique("pollinations", "", "", force_mode="api")
            elif g1_eng == "gemini":
                if allow_web_fallback:
                    _append_unique("gemini", "", "https://gemini.google.com/app", force_mode="web")
            else:
                if allow_web_fallback:
                    _append_unique(g1_eng, "", force_mode="web")

        # --- ② その他（APIキー設定済み / ローカル起動中 / 開いているタブのみ対象・13種） ---
        # groq -> gemini -> chatgpt -> grok -> claude -> perplexity -> deepseek -> qwen -> mistral -> openrouter -> ollama -> lmstudio -> chrome_builtin
        open_tabs = AIDedicatedWindowManager.get_open_tab_map(caller_page=page) if allow_web_fallback else {}

        for g2_eng in cls.GROUP2_CONDITIONAL_ENGINES:
            if g2_eng == "groq":
                if cls.has_api_key("groq", raw_api_key):
                    for gm in ["", "qwen/qwen3.8-27b", "openai/gpt-oss-120b", "llama-3.3-70b-versatile"]:
                        _append_unique("groq", gm, force_mode="api")
            elif g2_eng == "gemini":
                if cls.has_api_key("gemini", raw_api_key):
                    for gm in ["", "gemini-2.5-flash", "gemma-3-27b-it", "gemma-4-26b-a4b-it", "gemini-2.5-flash-lite"]:
                        _append_unique("gemini", gm, force_mode="api")
                    if allow_web_fallback:
                        _append_unique("gemini", "", "https://gemini.google.com/app", force_mode="web")
                elif allow_web_fallback and "gemini" in open_tabs:
                    _append_unique("gemini", "", open_tabs["gemini"], force_mode="web")
            elif g2_eng == "grok":
                if cls.has_api_key("grok", raw_api_key):
                    _append_unique("grok", "grok-3-mini", force_mode="api")
                    _append_unique("grok", "", force_mode="api")
                if allow_web_fallback and "grok" in open_tabs:
                    _append_unique("grok", "", open_tabs["grok"], force_mode="web")
            elif g2_eng == "deepseek":
                if cls.has_api_key("deepseek", raw_api_key):
                    _append_unique("deepseek", "deepseek-chat", force_mode="api")
                if allow_web_fallback and "deepseek" in open_tabs:
                    _append_unique("deepseek", "", open_tabs["deepseek"], force_mode="web")
            elif g2_eng == "openrouter":
                if cls.has_api_key("openrouter", raw_api_key):
                    _append_unique("openrouter", "", force_mode="api")
            elif g2_eng in ("chatgpt", "claude", "perplexity", "qwen", "mistral"):
                if allow_web_fallback and g2_eng in open_tabs:
                    _append_unique(g2_eng, "", open_tabs[g2_eng], force_mode="web")
            elif g2_eng in ("ollama", "lmstudio"):
                if cls.is_local_llm_running(g2_eng, raw_api_key):
                    _append_unique(g2_eng, "", force_mode="api")
            elif g2_eng == "chrome_builtin":
                if cls.is_chrome_builtin_available(page=page):
                    _append_unique("chrome_builtin", "", force_mode="api")

        return chain

    @classmethod
    def generate_comment_with_fallback(
        cls,
        engine: str = "gemini",
        post_url: str = "",
        post_text: str = "",
        action_type: str = "reply",
        target_name: str = "",
        api_key: str = "",
        custom_prompt: str = "",
        playwright = None,
        page = None,
        use_dedicated_window: bool = False,
        base_dir: str = ".",
        slot_id: int = 1,
        headless: bool = False,
        parent_post_text: str = "",
        prompt_config: Optional[dict] = None,
        model_name: str = "",
        fallback_spec: str = "",
        logger = None,
        media_info: str = "",
        author_id: str = "",
        my_account_id: str = "",
        profile_info: str = "",
        max_same_ai_attempts: int = 3,
        output_ng_words: Optional[list[str]] = None,
        recent_posts: Optional[list[str]] = None,
        quoted_text: str = "",
        recent_sent_messages: Optional[list[str]] = None,
    ) -> Tuple[bool, str, str]:
        """
        プライマリAI生成を実行し、生成不可/拒否応答時は同じAIへ最大3回まで再試行してからスキップする。
        エラー時は必要に応じて別モデル・別AIへ自動切替する統合エントリーポイント。
        AIエンジン欄のカンマ区切り指定（例: groq, gemini, duckai）にも対応。
        戻り値: (成功フラグ, 生成テキストまたはエラーメッセージ, 実際に使用されたラベル)
        """
        def _log(msg: str):
            if logger:
                try:
                    logger(msg)
                    return
                except Exception:
                    pass
            print(msg)

        eff_prompt_cfg = dict(prompt_config) if isinstance(prompt_config, dict) else ({} if (recent_posts or quoted_text or media_info or profile_info or author_id or my_account_id or recent_sent_messages) else prompt_config)
        if isinstance(eff_prompt_cfg, dict):
            eff_prompt_cfg["_runtime_media_info"] = media_info or eff_prompt_cfg.get("_runtime_media_info", "")
            eff_prompt_cfg["_runtime_profile_info"] = profile_info or eff_prompt_cfg.get("_runtime_profile_info", "")
            eff_prompt_cfg["_runtime_author_id"] = author_id or eff_prompt_cfg.get("_runtime_author_id", "")
            eff_prompt_cfg["_runtime_my_account_id"] = my_account_id or eff_prompt_cfg.get("_runtime_my_account_id", "")
            if recent_posts is not None:
                eff_prompt_cfg["_runtime_recent_posts"] = [str(p or "").strip() for p in recent_posts if str(p or "").strip()]
            if quoted_text:
                eff_prompt_cfg["_runtime_quoted_text"] = quoted_text
            if recent_sent_messages is not None:
                eff_prompt_cfg["_runtime_recent_sent_messages"] = [str(m or "").strip() for m in recent_sent_messages if str(m or "").strip()]
            if "_resolved_post_format" not in eff_prompt_cfg:
                raw_pf = str(eff_prompt_cfg.get("post_format", "__AUTO__") if "post_format" in eff_prompt_cfg else "__AUTO__").strip()
                eff_prompt_cfg["_resolved_post_format"] = cls._resolve_post_format_pattern(raw_pf)

        eng_entries = cls.parse_engine_list(engine, primary_model=model_name)
        prim_spec_eng, prim_mod, prim_ov = eng_entries[0]
        prim_key = prim_ov or api_key
        prim_eng, _ = cls.resolve_engine_and_url(prim_spec_eng, prim_key)
        prim_label = f"{prim_eng} ({prim_mod})" if prim_mod else prim_eng

        is_screening = bool(isinstance(eff_prompt_cfg, dict) and eff_prompt_cfg.get("_screening_mode"))
        sys_override = str(eff_prompt_cfg.get("_system_prompt_override") or "") if isinstance(eff_prompt_cfg, dict) else ""

        preview_prompt = cls.build_prompt(
            post_url,
            post_text,
            action_type,
            target_name,
            custom_prompt,
            parent_post_text=parent_post_text,
            prompt_config=eff_prompt_cfg,
            media_info=media_info,
            author_id=author_id,
            my_account_id=my_account_id,
            profile_info=profile_info,
            recent_posts=recent_posts,
            quoted_text=quoted_text,
            recent_sent_messages=recent_sent_messages,
        )
        est_prompt_tok = cls.estimate_tokens(preview_prompt)
        if not is_screening:
            _log(f"   📤 [AI送信プロンプト全文 / {prim_label}] (入力 {len(preview_prompt)}文字 / 目安約{est_prompt_tok} tok)")
            sys_msg = sys_override or cls.OPENAI_SYSTEM_PROMPTS.get(prim_eng, "")
            if sys_msg and cls.has_api_key(prim_eng, prim_key):
                _log(f"   | [system] {sys_msg}")
            _log("   --- 送信プロンプト開始 ---")
            for _pline in (preview_prompt.splitlines() or [""]):
                _log(f"   | {_pline}")
            _log("   --- 送信プロンプト終了 ---")

        def _attempt_one(cand_eng: str, cand_mod: str, cand_key: str, is_fb: bool) -> Tuple[bool, str]:
            # API専用モデルID（例: gemma-3-27b-it）がフォールバック指定されているがAPIキーが無い場合、
            # Web版ログイン画面を開かず即スキップして次のログイン不要サイトへ進める
            norm_ce = cls.normalize_engine(cand_eng)
            if is_fb and cand_mod and norm_ce in ("gemini", "grok", "deepseek") and not cls.has_api_key(norm_ce, cand_key) and not cls.is_web_url(cand_key):
                return False, f"{norm_ce} ({cand_mod}): APIキー未設定のためスキップ"

            cls._reset_last_call_meta(prompt_chars=len(preview_prompt))
            use_win = cls.should_launch_ai_window(
                cand_eng,
                cand_key,
                use_dedicated_window if not is_fb else False
            )
            if use_win:
                if playwright is None:
                    return False, f"{cand_eng}: Web連携用のブラウザセッションがありません"
                return AIDedicatedWindowManager.generate_and_copy_via_ai_window(
                    playwright=playwright,
                    post_url=post_url,
                    post_text=post_text,
                    engine=cand_eng,
                    action_type=action_type,
                    target_name=target_name,
                    api_key=cand_key,
                    custom_prompt=custom_prompt,
                    headless=headless,
                    base_dir=base_dir,
                    slot_id=slot_id,
                    parent_post_text=parent_post_text,
                    prompt_config=eff_prompt_cfg,
                    model_name=cand_mod,
                    is_fallback=is_fb,
                    caller_page=page
                )
            return cls.generate_comment(
                engine=cand_eng,
                post_url=post_url,
                post_text=post_text,
                action_type=action_type,
                target_name=target_name,
                api_key=cand_key,
                custom_prompt=custom_prompt,
                page=page,
                use_dedicated_window=use_dedicated_window,
                parent_post_text=parent_post_text,
                prompt_config=eff_prompt_cfg,
                model_name=cand_mod
            )

        def _recover_ai_window_if_needed():
            if cls.should_launch_ai_window(prim_spec_eng, prim_key, use_dedicated_window):
                try:
                    st_ai = AIDedicatedWindowManager._get_state()
                    cur_ai_p = getattr(st_ai, "ai_page", None)
                    if cur_ai_p is None or cur_ai_p.is_closed():
                        AIDedicatedWindowManager.close_ai_window()
                except Exception:
                    pass

        # 1. プライマリ試行（スキップする前に同じAIへ指定回数まで投げる）
        eff_max_attempts = max(1, int(max_same_ai_attempts if max_same_ai_attempts is not None else 3))
        eff_output_ng_words = [] if is_screening else list(output_ng_words or [])
        cls._push_screening_ctx(is_screening, sys_override)
        cls._push_output_ng_ctx(eff_output_ng_words)
        try:
            last_err = "生成結果が空でした"
            saw_skip_or_refusal = False
            last_skip_reason = "出力ルール対象外"

            for attempt_idx in range(1, eff_max_attempts + 1):
                try:
                    ok, res = _attempt_one(prim_spec_eng, prim_mod, prim_key, is_fb=False)
                except Exception as prim_exc:
                    ok, res = False, str(prim_exc)

                if ok and cls.is_prompt_echo(res, preview_prompt):
                    ok = False
                    res = "AIが入力プロンプト本文をそのまま返したため無効と判定しました"

                if ok:
                    if is_screening:
                        if res and res.strip():
                            s_pass, s_rsn, s_err = cls.parse_target_screening_response(res)
                            is_ref_scr, _ = cls.detect_ai_refusal_response(res)
                            if not s_err and not is_ref_scr:
                                return True, res.strip(), prim_label
                            last_err = s_rsn or "AI選別判定エラー"
                            if attempt_idx < eff_max_attempts:
                                _log(f"   🔄 [同一AI再試行 {attempt_idx}/{eff_max_attempts}回目失敗 → {attempt_idx + 1}回目 / {prim_label}] 判定不可 ({last_err}) のため同じAIへ再送信します...")
                                _recover_ai_window_if_needed()
                                time.sleep(0.5)
                                continue
                            return True, res.strip(), prim_label
                    else:
                        is_skip, skip_reason = cls.detect_skip_response(res)
                        is_refusal, ref_reason = cls.detect_ai_refusal_response(res)
                        is_ng_word, ng_hit = cls.detect_ai_output_ng_word(res, ng_words=eff_output_ng_words)
                        is_empty_or_loading = (not res or not res.strip() or cls.is_loading_placeholder(res))
                        if not is_skip and not is_refusal and not is_ng_word and not is_empty_or_loading:
                            out_clean = res.strip()
                            _log(cls.format_last_usage_log(prim_label, prompt_text=preview_prompt, output_text=out_clean))
                            return True, out_clean, prim_label

                        saw_skip_or_refusal = True
                        if is_skip:
                            eff_reason = skip_reason
                        elif is_refusal:
                            eff_reason = ref_reason
                        elif is_ng_word:
                            eff_reason = f"AI出力NG語句「{ng_hit}」検知のためスキップ"
                        else:
                            eff_reason = "空欄/生成未完了"
                        last_skip_reason = eff_reason
                        last_err = eff_reason
                        if attempt_idx < eff_max_attempts:
                            if is_ng_word or "AI出力NG語句" in eff_reason:
                                kind_lbl = "AI出力NG語句"
                            elif is_refusal and not is_skip:
                                kind_lbl = "AI作成拒否応答"
                            else:
                                kind_lbl = "生成不可/空欄"
                            _log(f"   🔄 [同一AI再試行 {attempt_idx}/{eff_max_attempts}回目 ({kind_lbl}) → {attempt_idx + 1}回目 / {prim_label}] 「{eff_reason}」のため、同じAIへ再送信します...")
                            _recover_ai_window_if_needed()
                            time.sleep(0.5)
                            continue

                        _log(cls.format_last_usage_log(prim_label, prompt_text=preview_prompt, output_text=f"[スキップ:{eff_reason}]"))
                        break
                else:
                    last_err = res or "生成結果が空でした"
                    if attempt_idx < eff_max_attempts:
                        _log(f"   🔄 [同一AI再試行 {attempt_idx}/{eff_max_attempts}回目失敗 → {attempt_idx + 1}回目 / {prim_label}] 理由: {last_err} → 同じAIへ再送信します...")
                        _recover_ai_window_if_needed()
                        time.sleep(0.5)
                        continue

            candidates = cls.build_fallback_chain(
                primary_engine=engine,
                primary_model=model_name,
                raw_api_key=api_key,
                fallback_spec=fallback_spec,
                allow_web_fallback=(playwright is not None),
                page=page,
            )
            if not candidates:
                if saw_skip_or_refusal and not is_screening:
                    skip_token = f"{cls.SKIP_SIGNAL_PREFIX}{last_skip_reason}"
                    if eff_max_attempts == 1:
                        _log(f"   ⏭️ [生成不可スキップ / {prim_label}] 同一AI再試行OFFのため、拒否文・NG語句・定型文は送らずスキップします（「{last_skip_reason}」）")
                    else:
                        _log(f"   ⏭️ [{eff_max_attempts}回連続生成不可スキップ / {prim_label}] 同じAIへ{eff_max_attempts}回送信しても生成されなかったため、拒否文・NG語句・定型文は送らずスキップします（「{last_skip_reason}」）")
                    return True, skip_token, prim_label
                return False, last_err, prim_label

            if saw_skip_or_refusal and not is_screening:
                if eff_max_attempts == 1:
                    _log(f"   ⚠️ [生成不可/スキップ / {prim_label}] 「{last_skip_reason}」のため、①→②順で別AI/モデルへ自動切替します")
                else:
                    _log(f"   ⚠️ [{eff_max_attempts}回連続生成不可/スキップ / {prim_label}] 同じAIへ{eff_max_attempts}回試行しても生成されなかったため（「{last_skip_reason}」）、①→②順で別AI/モデルへ自動切替します")
            else:
                _log(f"   ⚠️ AI{'判定' if is_screening else '生成'}失敗 ({prim_label} / {eff_max_attempts}回試行後 / 理由: {last_err}) → ①→②順で別AI/モデルへ自動切替します")

            total = len(candidates)
            for idx, (cand_eng, cand_mod, cand_key) in enumerate(candidates, 1):
                norm_c = cls.normalize_engine(cand_eng)
                is_g1 = (norm_c in cls.GROUP1_NO_AUTH_ENGINES and (norm_c != "gemini" or cls.is_web_url(cand_key) or not cls.has_api_key("gemini", cand_key)))
                grp_tag = "①ログイン・API不要" if is_g1 else "②その他(API/ローカル/開タブ)"
                cand_label = f"{cand_eng} ({cand_mod})" if cand_mod else cand_eng
                _log(f"   🔄 [AI自動切替 {idx}/{total} / {grp_tag}] {cand_label} で再試行中...")
                try:
                    fb_ok, fb_res = _attempt_one(cand_eng, cand_mod, cand_key, is_fb=True)
                    if fb_ok and cls.is_prompt_echo(fb_res, preview_prompt):
                        fb_ok = False
                        fb_res = "AIが入力プロンプト本文をそのまま返したため無効と判定しました"
                    if fb_ok:
                        if is_screening:
                            if fb_res and fb_res.strip():
                                s_pass_fb, s_rsn_fb, s_err_fb = cls.parse_target_screening_response(fb_res)
                                is_ref_fb, _ = cls.detect_ai_refusal_response(fb_res)
                                if not s_err_fb and not is_ref_fb:
                                    return True, fb_res.strip(), cand_label
                                last_err = s_rsn_fb or "AI選別判定エラー"
                                _log(f"      ↳ 切替失敗 ({cand_label}): {last_err}")
                                continue
                        else:
                            is_fb_skip, fb_skip_reason = cls.detect_skip_response(fb_res)
                            is_fb_refusal, fb_ref_reason = cls.detect_ai_refusal_response(fb_res)
                            is_fb_ng, fb_ng_hit = cls.detect_ai_output_ng_word(fb_res, ng_words=eff_output_ng_words)
                            is_fb_empty = (not fb_res or not fb_res.strip() or cls.is_loading_placeholder(fb_res))
                            if is_fb_refusal or is_fb_empty:
                                saw_skip_or_refusal = True
                                eff_fb_reason = fb_ref_reason if is_fb_refusal else "空欄/生成未完了"
                                last_skip_reason = eff_fb_reason
                                last_err = eff_fb_reason
                                _log(f"      ↳ 切替先も{'作成拒否応答' if is_fb_refusal else '空出力'} ({cand_label}): {eff_fb_reason} → 次のAI候補へ進みます")
                                continue
                            if is_fb_skip or is_fb_ng:
                                eff_fb_reason = fb_skip_reason if is_fb_skip else f"AI出力NG語句「{fb_ng_hit}」検知のためスキップ"
                                skip_token = f"{cls.SKIP_SIGNAL_PREFIX}{eff_fb_reason}"
                                _log(cls.format_last_usage_log(cand_label, prompt_text=preview_prompt, output_text=f"[スキップ:{eff_fb_reason}]"))
                                if is_fb_ng or "AI出力NG語句" in eff_fb_reason:
                                    _log(f"   ⏭️ [AI出力NG語句スキップ / {cand_label}] 「{eff_fb_reason}」→ 送信・定型文フォールバックせず安全スキップします")
                                else:
                                    _log(f"   ⏭️ [AI出力ルール判定スキップ / {cand_label}] 「{eff_fb_reason}」→ 定型文は使わずこのポストをスキップします")
                                return True, skip_token, cand_label
                            if fb_res and fb_res.strip():
                                out_clean = fb_res.strip()
                                _log(cls.format_last_usage_log(cand_label, prompt_text=preview_prompt, output_text=out_clean))
                                return True, out_clean, cand_label
                    last_err = fb_res or "生成結果が空でした"
                    _log(f"      ↳ 切替失敗 ({cand_label}): {last_err}")
                except Exception as fb_e:
                    last_err = str(fb_e)
                    _log(f"      ↳ 切替エラー ({cand_label}): {last_err}")

            if saw_skip_or_refusal and not is_screening:
                skip_token = f"{cls.SKIP_SIGNAL_PREFIX}{last_skip_reason}"
                _log(f"   ⏭️ [全AI候補スキップ/生成不可 / {prim_label}] 切替先でも生成されなかったため安全スキップします（「{last_skip_reason}」）")
                return True, skip_token, prim_label
            return False, last_err, prim_label
        finally:
            cls._pop_output_ng_ctx()
            cls._pop_screening_ctx()

    @classmethod
    def _push_screening_ctx(cls, active: bool, sys_prompt: str = ""):
        if not hasattr(cls, "_screening_tls"):
            cls._screening_tls = threading.local()
        stack = getattr(cls._screening_tls, "stack", None)
        if stack is None:
            stack = []
            cls._screening_tls.stack = stack
        stack.append((bool(active), str(sys_prompt or "")))

    @classmethod
    def _pop_screening_ctx(cls):
        tls = getattr(cls, "_screening_tls", None)
        stack = getattr(tls, "stack", None) if tls else None
        if stack:
            stack.pop()

    @classmethod
    def _screening_mode_active(cls) -> bool:
        tls = getattr(cls, "_screening_tls", None)
        stack = getattr(tls, "stack", None) if tls else None
        return bool(stack and stack[-1][0])

    @classmethod
    def _get_effective_system_prompt(cls, engine: str) -> str:
        tls = getattr(cls, "_screening_tls", None)
        stack = getattr(tls, "stack", None) if tls else None
        if stack and stack[-1][0] and stack[-1][1]:
            return stack[-1][1]
        return cls.OPENAI_SYSTEM_PROMPTS.get(engine, "")

    @classmethod
    def _push_output_ng_ctx(cls, ng_words: Optional[list[str]] = None):
        if not hasattr(cls, "_output_ng_tls"):
            cls._output_ng_tls = threading.local()
        stack = getattr(cls._output_ng_tls, "stack", None)
        if stack is None:
            stack = []
            cls._output_ng_tls.stack = stack
        stack.append([str(w).strip() for w in (ng_words or []) if str(w or "").strip()])

    @classmethod
    def _pop_output_ng_ctx(cls):
        tls = getattr(cls, "_output_ng_tls", None)
        stack = getattr(tls, "stack", None) if tls else None
        if stack:
            stack.pop()

    @classmethod
    def _get_active_output_ng_words(cls) -> list[str]:
        tls = getattr(cls, "_output_ng_tls", None)
        stack = getattr(tls, "stack", None) if tls else None
        return list(stack[-1]) if stack else []

    @classmethod
    def parse_target_screening_response(cls, raw_response: str) -> Tuple[bool, str, bool]:
        """
        ターゲット選別AIの応答を解析し (is_pass, reason, is_ambiguous_or_error) を返す。
        OK_MATCH / PASS / 合格 で始まる明示的な肯定のみ合格とし、迷う・SKIP・空欄は安全側で除外する。
        """
        s = str(raw_response or "").strip()
        if not s:
            return False, "判定出力が空欄のため安全スキップ", True
        if cls.is_skip_token_prefix(s):
            return False, cls.extract_skip_reason(s), False

        first_line = ""
        for ln in s.splitlines():
            ln_s = ln.strip()
            if ln_s:
                first_line = ln_s
                break
        if not first_line:
            return False, "判定出力が空欄のため安全スキップ", True

        norm = first_line
        for lq, rq in [('"', '"'), ("'", "'"), ("「", "」"), ("『", "』"), ("【", "】"), ("`", "`")]:
            if norm.startswith(lq) and norm.endswith(rq) and len(norm) >= 2:
                norm = norm[1:-1].strip()

        m_skip = re.match(
            r"^(?:【?\s*(?:SKIP|TARGET_NG|NG|NO_MATCH|NO|対象外|除外|不合格|該当なし|スキップ|見送り)\s*】?)\s*(?:[:：\-｜|]\s*(.*))?$",
            norm,
            re.IGNORECASE,
        )
        if m_skip:
            rsn = (m_skip.group(1) or "").strip() or "条件不一致"
            return False, rsn[:60], False

        m_pass = re.match(
            r"^(?:【?\s*(?:OK_MATCH|TARGET_OK|PASS|MATCH|OK|YES|合格|対象|一致)\s*】?)\s*(?:[:：\-｜|]\s*(.*))?$",
            norm,
            re.IGNORECASE,
        )
        if m_pass:
            rsn = (m_pass.group(1) or "").strip() or "ターゲット条件一致"
            if any(neg in rsn for neg in ("対象外", "不合格", "該当しない", "一致しない", "判断できない", "判断不可", "スキップ")):
                return False, rsn[:60], False
            return True, rsn[:60], False

        is_skip_tok, skip_rsn = cls.detect_skip_response(norm)
        if is_skip_tok:
            return False, (skip_rsn or "対象外")[:60], False

        is_ref_tok, ref_rsn = cls.detect_ai_refusal_response(s, norm)
        if is_ref_tok:
            return False, (ref_rsn or "AI判定拒否")[:60], False

        if any(neg in norm for neg in ("対象外", "不合格", "該当しない", "一致しない", "店舗", "スカウト", "業者", "男性客", "判断できない")):
            return False, norm[:60], False

        return False, f"判定形式不明のため安全スキップ ({norm[:35]})", True

    @classmethod
    def evaluate_target_match(
        cls,
        engine: str = "gemini",
        api_key: str = "",
        target_screen_name: str = "",
        display_name: str = "",
        post_url: str = "",
        post_text: str = "",
        parent_post_text: str = "",
        profile_info: str = "",
        recent_posts: Optional[list[str]] = None,
        target_condition: str = "",
        exclude_condition: str = "",
        action_label: str = "送信・反応",
        playwright = None,
        page = None,
        use_dedicated_window: bool = False,
        base_dir: str = ".",
        slot_id: int = 1,
        headless: bool = False,
        model_name: str = "",
        fallback_spec: str = "",
        logger = None,
        max_same_ai_attempts: int = 3,
    ) -> Tuple[bool, str, bool, str]:
        """
        ターゲット候補が「狙いたい条件」に合致し「除外条件」に該当しないかをAIで精密判定する。
        戻り値: (is_pass: bool, reason: str, is_error: bool, used_label: str)
        """
        tgt_cond = str(target_condition or "").strip() or "仕事先・働き先・在籍先を探している女性本人のアカウント"
        exc_cond = str(exclude_condition or "").strip() or "店舗公式、出勤宣伝、スカウト・紹介業者、男性客・体験談、Bot、判断不能アカウント"

        recent_lines = [str(p).strip() for p in (recent_posts or []) if str(p or "").strip()]
        recent_block = "\n".join(f"  - {ln[:220]}" for ln in recent_lines[:3]) if recent_lines else "  (未取得)"

        screening_prompt = f"""あなたはX(Twitter)アカウントの厳格なターゲット審査担当です。
以下のユーザーに対して「{action_label}」を行ってよい対象か判定してください。

【合格（対象とする）条件】
{tgt_cond}

【除外（SKIPとする）条件】
{exc_cond}

【判定ルール（厳守）】
1. ユーザーID・表示名・プロフィール・ヒットした投稿・直近ポストを総合して厳しく判定すること。
2. キーワードが含まれていても、店舗・キャストの出勤宣伝・スカウト/仲介業者・男性客のレポ/感想・無関係な雑談であれば必ず SKIP にすること。
3. 情報が不足していて「対象本人かどうか判断できない／怪しい」場合も、誤爆防止のため必ず SKIP にすること。
4. 出力は必ず次のどちらかの形式で「1行のみ」出力すること（前置き・解説・複数行は禁止）：
   - 合格の場合: OK_MATCH: 短い合格理由
   - 除外の場合: SKIP: 短い除外理由

【対象ユーザー情報】
・ユーザーID: @{str(target_screen_name or '').lstrip('@') or '不明'}
・表示名: {display_name or '(未取得)'}
・プロフィール(自己紹介等): {profile_info or '(未取得)'}
・対象URL: {post_url or 'なし'}
・ヒットした投稿本文:
\"\"\"
{(post_text or '').strip() or '(なし)'}
\"\"\"
・会話の元ポスト:
\"\"\"
{(parent_post_text or '').strip() or '(なし)'}
\"\"\"
・直近のタイムライン投稿:
{recent_block}"""

        screen_cfg = {
            "_raw_prompt_override": screening_prompt,
            "_screening_mode": True,
            "_system_prompt_override": "あなたはXアカウントの厳格なターゲット審査担当です。必ず『OK_MATCH: 理由』または『SKIP: 理由』の1行のみを出力してください。",
        }

        ok_ai, raw_out, used_lbl = cls.generate_comment_with_fallback(
            engine=engine,
            post_url=post_url,
            post_text=post_text,
            action_type="screen",
            target_name=display_name or target_screen_name,
            api_key=api_key,
            custom_prompt="",
            playwright=playwright,
            page=page,
            use_dedicated_window=use_dedicated_window,
            base_dir=base_dir,
            slot_id=slot_id,
            headless=headless,
            parent_post_text=parent_post_text,
            prompt_config=screen_cfg,
            model_name=model_name,
            fallback_spec=fallback_spec,
            logger=logger,
            profile_info=profile_info,
            author_id=target_screen_name,
            max_same_ai_attempts=max_same_ai_attempts,
        )
        if not ok_ai:
            return False, str(raw_out or "AI判定実行エラー"), True, used_lbl
        is_pass, reason, is_err = cls.parse_target_screening_response(raw_out)
        return is_pass, reason, is_err, used_lbl

    # -------------------------------------------------------------
    # 各エンジン別 API 実装
    # -------------------------------------------------------------

    @classmethod
    def _call_gemini(cls, prompt: str, api_key: str = "", model_name: str = "") -> str:
        key = cls._clean_secret_value(api_key) or cls._clean_secret_value(os.environ.get("GEMINI_API_KEY", ""))
        if not key:
            raise ValueError("Gemini APIキーが設定されていません。Excelの「AI APIキー」に入力するか「AI専用ウィンドウ連携=1」を使用してください。")

        pinned = (model_name or "").strip()
        model_candidates = [pinned] if pinned else ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash"]
        last_err = None
        for m_name in model_candidates:
            m_low = m_name.lower()
            is_gemma4 = "gemma-4" in m_low
            is_thinking = is_gemma4 or ("gemini-2.5" in m_low) or ("gemini-3" in m_low)
            gen_cfg = {
                "temperature": 0.7,
                "maxOutputTokens": 600 if is_thinking else 240,
                "topP": 0.95
            }
            if is_gemma4:
                gen_cfg["thinkingConfig"] = {"thinkingLevel": "minimal"}

            payload = {
                "contents": [{"parts": [{"text": prompt}]}],
                "generationConfig": gen_cfg,
            }
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{m_name}:generateContent?key={key}"

            def _post_gemini(body: dict) -> str:
                req = urllib.request.Request(
                    url,
                    data=json.dumps(body).encode("utf-8"),
                    headers={
                        "Content-Type": "application/json",
                        "Accept": "application/json",
                        "User-Agent": cls.DEFAULT_HTTP_USER_AGENT,
                    }
                )
                with urllib.request.urlopen(req, timeout=18) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                    candidates = data.get("candidates", [])
                    if not candidates:
                        raise ValueError("Geminiから有効な回答が得られませんでした")
                    content = candidates[0].get("content", {})
                    parts = content.get("parts", [])
                    if not parts:
                        raise ValueError("Geminiの回答パーツが空です")
                    non_thought_texts = [p.get("text", "") for p in parts if not p.get("thought") and p.get("text")]
                    out_txt = "\n".join(non_thought_texts) if non_thought_texts else parts[-1].get("text", "")
                    usage_meta = data.get("usageMetadata") or {}
                    cls._set_last_call_meta(
                        engine="gemini",
                        model=m_name,
                        prompt_tokens=usage_meta.get("promptTokenCount"),
                        completion_tokens=usage_meta.get("candidatesTokenCount"),
                        thoughts_tokens=usage_meta.get("thoughtsTokenCount"),
                        total_tokens=usage_meta.get("totalTokenCount"),
                        prompt_chars=len(prompt),
                        output_chars=len(out_txt),
                        estimated=False if usage_meta else True,
                    )
                    return out_txt

            try:
                return _post_gemini(payload)
            except urllib.error.HTTPError as he:
                if he.code == 400 and "thinkingConfig" in gen_cfg:
                    try:
                        he.close()
                    except Exception:
                        pass
                    try:
                        fallback_cfg = {k: v for k, v in gen_cfg.items() if k != "thinkingConfig"}
                        fallback_body = {"contents": payload["contents"], "generationConfig": fallback_cfg}
                        return _post_gemini(fallback_body)
                    except urllib.error.HTTPError as he2:
                        last_err = RuntimeError(cls._format_http_error(he2, "Gemini"))
                        if he2.code == 404 and not pinned:
                            continue
                        raise last_err
                last_err = RuntimeError(cls._format_http_error(he, "Gemini"))
                if he.code == 404 and not pinned:
                    continue
                raise last_err
            except Exception as e:
                last_err = e
                raise
        raise last_err or ValueError("Gemini API呼び出しに失敗しました")

    @classmethod
    def _call_groq(cls, prompt: str, api_key: str = "", model_name: str = "") -> str:
        key = cls._clean_secret_value(api_key) or cls._clean_secret_value(os.environ.get("GROQ_API_KEY", ""))
        if not key:
            raise ValueError("Groq APIキーが設定されていません。Excelの「AI APIキー / 接続URL」または環境変数 GROQ_API_KEY に入力してください。")

        eff_model = (model_name or "").strip() or os.environ.get("GROQ_MODEL", "").strip() or "llama-3.3-70b-versatile"
        m_low = eff_model.lower()
        messages = [
            {"role": "system", "content": cls._get_effective_system_prompt("groq")},
            {"role": "user", "content": prompt}
        ]

        url = "https://api.groq.com/openai/v1/chat/completions"
        is_qwen3 = "qwen3" in m_low
        is_gpt_oss = "gpt-oss" in m_low
        is_reasoning = is_qwen3 or is_gpt_oss or ("deepseek-r1" in m_low) or ("qwq" in m_low)

        payload = {
            "model": eff_model,
            "messages": messages,
            "temperature": 0.7,
        }
        if is_qwen3:
            # Qwen3/3.8系は思考OFF(none)にしてトークン消費を節約しつつ本文だけ取得
            payload["reasoning_effort"] = "none"
            payload["max_completion_tokens"] = 512
        elif is_gpt_oss:
            # gpt-oss系はlow + 十分な完了トークン上限で本文欠損を防ぐ
            payload["reasoning_effort"] = "low"
            payload["max_completion_tokens"] = 1024
        elif is_reasoning:
            # deepseek-r1 / qwq等の思考モデルはlow + hidden + 十分な完了トークン上限で本文欠損を防ぐ
            payload["reasoning_effort"] = "low"
            payload["reasoning_format"] = "hidden"
            payload["max_completion_tokens"] = 1024
        else:
            payload["max_tokens"] = 180

        def _post_groq(body: dict) -> str:
            req = urllib.request.Request(
                url,
                data=json.dumps(body).encode("utf-8"),
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json",
                    "Authorization": f"Bearer {key}",
                    # CloudflareがPython-urllibをError 1010 (403)でブロックするのを防止
                    "User-Agent": cls.DEFAULT_HTTP_USER_AGENT,
                }
            )
            with urllib.request.urlopen(req, timeout=20) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                out_txt = data["choices"][0]["message"].get("content") or ""
                usage = data.get("usage") or {}
                cls._set_last_call_meta(
                    engine="groq",
                    model=data.get("model") or eff_model,
                    prompt_tokens=usage.get("prompt_tokens"),
                    completion_tokens=usage.get("completion_tokens"),
                    total_tokens=usage.get("total_tokens"),
                    prompt_chars=len(prompt),
                    output_chars=len(out_txt),
                    estimated=False if usage else True,
                )
                return out_txt

        try:
            return _post_groq(payload)
        except urllib.error.HTTPError as he:
            # 一部モデルでreasoning_effort/reasoning_formatが非対応で400となった場合は最小構成で自動リトライ
            if he.code == 400 and is_reasoning:
                try:
                    he.close()
                except Exception:
                    pass
                fallback_payload = {
                    "model": eff_model,
                    "messages": messages,
                    "max_completion_tokens": 1024,
                    "temperature": 0.7,
                }
                try:
                    return _post_groq(fallback_payload)
                except urllib.error.HTTPError as he2:
                    raise RuntimeError(cls._format_http_error(he2, "Groq"))
            raise RuntimeError(cls._format_http_error(he, "Groq"))

    @classmethod
    def _call_openrouter(cls, prompt: str, api_key: str = "", model_name: str = "") -> str:
        key = cls._clean_secret_value(api_key) or cls._clean_secret_value(os.environ.get("OPENROUTER_API_KEY", ""))
        if not key:
            raise ValueError("OpenRouter APIキーが設定されていません。Excelの「AI APIキー / 接続URL」または環境変数 OPENROUTER_API_KEY に入力してください。")

        url = "https://openrouter.ai/api/v1/chat/completions"
        pinned = (model_name or "").strip()
        free_models = [pinned] if pinned else [
            "meta-llama/llama-3.3-70b-instruct:free",
            "google/gemini-2.0-flash-exp:free",
            "deepseek/deepseek-chat-v3-0324:free",
            "qwen/qwen-2.5-72b-instruct:free",
        ]
        last_err = None
        for m_name in free_models:
            payload = {
                "model": m_name,
                "messages": [
                    {"role": "system", "content": cls._get_effective_system_prompt("openrouter")},
                    {"role": "user", "content": prompt}
                ],
                "max_tokens": 220,
                "temperature": 0.7
            }
            req = urllib.request.Request(
                url,
                data=json.dumps(payload).encode("utf-8"),
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json",
                    "Authorization": f"Bearer {key}",
                    "User-Agent": cls.DEFAULT_HTTP_USER_AGENT,
                    "HTTP-Referer": "https://github.com/shinky0924-wq/XAutoTool_",
                    "X-Title": "XAutoTool"
                }
            )
            try:
                with urllib.request.urlopen(req, timeout=18) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                    out_txt = data["choices"][0]["message"].get("content") or ""
                    usage = data.get("usage") or {}
                    cls._set_last_call_meta(
                        engine="openrouter",
                        model=data.get("model") or m_name,
                        prompt_tokens=usage.get("prompt_tokens"),
                        completion_tokens=usage.get("completion_tokens"),
                        total_tokens=usage.get("total_tokens"),
                        prompt_chars=len(prompt),
                        output_chars=len(out_txt),
                        estimated=False if usage else True,
                    )
                    return out_txt
            except urllib.error.HTTPError as he:
                last_err = RuntimeError(cls._format_http_error(he, "OpenRouter"))
                if he.code in (400, 404, 429, 503) and not pinned:
                    continue
                raise last_err
            except Exception as e:
                last_err = e
                if not pinned:
                    continue
                raise
        raise last_err or ValueError("OpenRouter API呼び出しに失敗しました")

    @classmethod
    def _call_deepseek(cls, prompt: str, api_key: str = "", model_name: str = "") -> str:
        key = cls._clean_secret_value(api_key) or cls._clean_secret_value(os.environ.get("DEEPSEEK_API_KEY", ""))
        if not key:
            raise ValueError("DeepSeek APIキーが設定されていません。https://chat.deepseek.com/ のWeb連携またはAPIキーを入力してください。")

        url = "https://api.deepseek.com/chat/completions"
        eff_model = (model_name or "").strip() or "deepseek-chat"
        payload = {
            "model": eff_model,
            "messages": [
                {"role": "system", "content": cls._get_effective_system_prompt("deepseek")},
                {"role": "user", "content": prompt}
            ],
            "max_tokens": 400 if "reasoner" in eff_model.lower() else 160,
            "temperature": 0.7
        }
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "Accept": "application/json",
                "Authorization": f"Bearer {key}",
                "User-Agent": cls.DEFAULT_HTTP_USER_AGENT,
            }
        )
        try:
            with urllib.request.urlopen(req, timeout=18) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                out_txt = data["choices"][0]["message"].get("content") or ""
                usage = data.get("usage") or {}
                cls._set_last_call_meta(
                    engine="deepseek",
                    model=data.get("model") or eff_model,
                    prompt_tokens=usage.get("prompt_tokens"),
                    completion_tokens=usage.get("completion_tokens"),
                    total_tokens=usage.get("total_tokens"),
                    prompt_chars=len(prompt),
                    output_chars=len(out_txt),
                    estimated=False if usage else True,
                )
                return out_txt
        except urllib.error.HTTPError as he:
            raise RuntimeError(cls._format_http_error(he, "DeepSeek"))

    @classmethod
    def _call_ollama(cls, prompt: str, endpoint: str = "http://localhost:11434", model_name: str = "") -> str:
        base = endpoint.rstrip("/")
        url = f"{base}/api/generate"
        eff_model = (model_name or "").strip() or "llama3"
        payload = {
            "model": eff_model,
            "prompt": prompt,
            "stream": False
        }

        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"}
        )
        with urllib.request.urlopen(req, timeout=25) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            out_txt = data.get("response", "")
            pt = data.get("prompt_eval_count")
            ct = data.get("eval_count")
            cls._set_last_call_meta(
                engine="ollama",
                model=data.get("model") or eff_model,
                prompt_tokens=pt,
                completion_tokens=ct,
                total_tokens=(int(pt) + int(ct)) if (pt is not None and ct is not None) else None,
                prompt_chars=len(prompt),
                output_chars=len(out_txt),
                estimated=False if (pt is not None or ct is not None) else True,
            )
            return out_txt

    @classmethod
    def _call_chrome_builtin(cls, page, prompt: str) -> str:
        """
        Chrome 128+ 内蔵の Gemini Nano Prompt API (window.ai.languageModel / LanguageModel) を直接実行
        """
        js_code = """
        async (promptText) => {
            const ai = window.ai || (window.chrome && window.chrome.ai);
            if (ai && ai.languageModel) {
                const capabilities = await ai.languageModel.capabilities();
                if (capabilities.available === 'no') {
                    throw new Error("Chrome 内蔵 AI はご利用の端末で現在サポートされていません");
                }
                const session = await ai.languageModel.create();
                const result = await session.prompt(promptText);
                if (session.destroy) session.destroy();
                return result;
            }
            if (window.LanguageModel) {
                const avail = window.LanguageModel.availability ? await window.LanguageModel.availability() : 'available';
                if (avail === 'unavailable' || avail === 'no') {
                    throw new Error("Chrome LanguageModel が利用不可です");
                }
                const session = await window.LanguageModel.create();
                const result = await session.prompt(promptText);
                if (session.destroy) session.destroy();
                return result;
            }
            throw new Error("Chrome 内蔵 AI (window.ai) が未有効化です");
        }
        """
        res = page.evaluate(js_code, prompt)
        out_txt = str(res)
        cls._set_last_call_meta(
            engine="chrome_builtin",
            model="gemini-nano",
            prompt_tokens=cls.estimate_tokens(prompt),
            completion_tokens=cls.estimate_tokens(out_txt),
            prompt_chars=len(prompt),
            output_chars=len(out_txt),
            estimated=True,
        )
        return out_txt

    @classmethod
    def _call_grok(cls, prompt: str, api_key: str = "", model_name: str = "") -> str:
        key = cls._clean_secret_value(api_key) or cls._clean_secret_value(os.environ.get("XAI_API_KEY", ""))
        if not key:
            raise ValueError("xAI Grok APIキーが設定されていません。Excelの「AI APIキー / 接続URL」に入力してください。")

        url = "https://api.x.ai/v1/chat/completions"
        eff_model = (model_name or "").strip() or "grok-beta"
        payload = {
            "model": eff_model,
            "messages": [
                {"role": "system", "content": cls._get_effective_system_prompt("grok")},
                {"role": "user", "content": prompt}
            ],
            "max_tokens": 150,
            "temperature": 0.7
        }

        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "Accept": "application/json",
                "Authorization": f"Bearer {key}",
                "User-Agent": cls.DEFAULT_HTTP_USER_AGENT,
            }
        )
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                out_txt = data["choices"][0]["message"].get("content") or ""
                usage = data.get("usage") or {}
                cls._set_last_call_meta(
                    engine="grok",
                    model=data.get("model") or eff_model,
                    prompt_tokens=usage.get("prompt_tokens"),
                    completion_tokens=usage.get("completion_tokens"),
                    total_tokens=usage.get("total_tokens"),
                    prompt_chars=len(prompt),
                    output_chars=len(out_txt),
                    estimated=False if usage else True,
                )
                return out_txt
        except urllib.error.HTTPError as he:
            raise RuntimeError(cls._format_http_error(he, "xAI Grok"))

    @classmethod
    def _call_lmstudio(cls, prompt: str, endpoint: str = "http://localhost:1234", model_name: str = "") -> str:
        base = endpoint.rstrip("/")
        url = f"{base}/v1/chat/completions"
        payload = {
            "messages": [
                {"role": "system", "content": cls._get_effective_system_prompt("lmstudio")},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.7,
            "max_tokens": 150
        }
        if (model_name or "").strip():
            payload["model"] = model_name.strip()

        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"}
        )
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            out_txt = data["choices"][0]["message"].get("content") or ""
            usage = data.get("usage") or {}
            cls._set_last_call_meta(
                engine="lmstudio",
                model=data.get("model") or (model_name or "").strip() or "lmstudio",
                prompt_tokens=usage.get("prompt_tokens"),
                completion_tokens=usage.get("completion_tokens"),
                total_tokens=usage.get("total_tokens"),
                prompt_chars=len(prompt),
                output_chars=len(out_txt),
                estimated=False if usage else True,
            )
            return out_txt

    @classmethod
    def _call_pollinations(cls, prompt: str, model_name: str = "") -> str:
        """Pollinations.ai (APIキー・ログイン不要 テキスト生成) 呼び出し"""
        eff_model = (model_name or "").strip() or "openai"
        url_openai = "https://text.pollinations.ai/openai"
        payload = {
            "model": eff_model,
            "messages": [
                {"role": "system", "content": cls._get_effective_system_prompt("pollinations")},
                {"role": "user", "content": prompt},
            ],
            "temperature": 0.7,
        }
        try:
            req = urllib.request.Request(
                url_openai,
                data=json.dumps(payload).encode("utf-8"),
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json",
                    "User-Agent": cls.DEFAULT_HTTP_USER_AGENT,
                },
            )
            with urllib.request.urlopen(req, timeout=25) as resp:
                raw_body = resp.read().decode("utf-8", errors="ignore").strip()
                out_txt = ""
                model_used = eff_model
                usage = {}
                try:
                    data = json.loads(raw_body)
                    if isinstance(data, dict) and data.get("choices"):
                        out_txt = data["choices"][0]["message"].get("content") or ""
                        model_used = data.get("model") or eff_model
                        usage = data.get("usage") or {}
                except Exception:
                    out_txt = raw_body
                if out_txt:
                    cls._set_last_call_meta(
                        engine="pollinations",
                        model=model_used,
                        prompt_tokens=usage.get("prompt_tokens") if isinstance(usage, dict) else None,
                        completion_tokens=usage.get("completion_tokens") if isinstance(usage, dict) else None,
                        total_tokens=usage.get("total_tokens") if isinstance(usage, dict) else None,
                        prompt_chars=len(prompt),
                        output_chars=len(out_txt),
                        estimated=False if usage else True,
                    )
                    return out_txt
        except urllib.error.HTTPError as he:
            # openai互換エンドポイントで失敗した場合はシンプルPOSTエンドポイントを試行
            try:
                he.close()
            except Exception:
                pass
        except Exception:
            pass

        # シンプルGET/POSTフォールバック
        from urllib.parse import quote as _url_quote
        q_url = f"https://text.pollinations.ai/{_url_quote(prompt[:1800], safe='')}?model={_url_quote(eff_model)}"
        req2 = urllib.request.Request(
            q_url,
            headers={
                "Accept": "text/plain",
                "User-Agent": cls.DEFAULT_HTTP_USER_AGENT,
            },
        )
        with urllib.request.urlopen(req2, timeout=25) as resp2:
            out_txt2 = resp2.read().decode("utf-8", errors="ignore").strip()
            cls._set_last_call_meta(
                engine="pollinations",
                model=eff_model,
                prompt_tokens=cls.estimate_tokens(prompt),
                completion_tokens=cls.estimate_tokens(out_txt2),
                prompt_chars=len(prompt),
                output_chars=len(out_txt2),
                estimated=True,
            )
            return out_txt2

    @staticmethod
    def _sanitize_output(text: str) -> str:
        """生成結果から見出し・挨拶・文字数メモ・引用符・<think>思考タグなどをクリーニングし、自然な本文のみを抽出"""
        clean = (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
        if not clean:
            return ""
        clean = re.sub(r"<think>.*?</think>", "", clean, flags=re.DOTALL | re.IGNORECASE).strip()
        if clean.lower().startswith("<think>"):
            return ""

        # 万が一3案の比較後に「最適案」「最終案」等を出力した場合は、その後の本文を優先抽出
        final_pick_match = re.search(
            r"(?:^|\n)\s*(?:【\s*(?:最適案|最終案|選んだ(?:返信|案|メッセージ)|採用案|ベスト案)\s*】|\*{0,2}(?:最適案|最終案|選んだ(?:返信|案|メッセージ)|採用案|ベスト案)\*{0,2}\s*[:：])\s*\n?(.*)$",
            clean,
            re.DOTALL,
        )
        if final_pick_match and final_pick_match.group(1).strip():
            clean = final_pick_match.group(1).strip()

        # 複数案が出力された場合は最初の案のみ採用
        split_multi = re.split(
            r"\n\s*(?:【\s*(?:案|候補|パターン)?\s*[2２②][^】]*】|(?:案|候補|パターン)\s*[2２②]\s*[:：]|[2２][\.．\)）]\s+|②\s*|---+\s*\n)",
            clean,
            maxsplit=1,
        )
        if len(split_multi) > 1 and split_multi[0].strip():
            clean = split_multi[0].strip()
            clean = re.sub(r"^(?:[1１][\.．\)）]\s+|①\s*)", "", clean).strip()

        # Duck.ai等の「下書き / コピー」カード本体が含まれる場合、カードヘッダ直後の本文を優先抽出
        card_match = re.search(
            r"(?:^|\n)\s*(?:下書き|Draft)\s*(?:\n|\s+)(?:コピー(?:する)?|コードをコピー|Copy(?:\s*code)?)\s*\n(.*)$",
            clean,
            re.DOTALL | re.IGNORECASE,
        )
        if card_match and card_match.group(1).strip():
            clean = card_match.group(1).strip()

        # 先頭の前置き行・ラベル行・モデル名・Web UIカード見出し・AIメタ発言を段階的に除去
        _status_noise_pat = (
            r"(?:(?:応答|回答|返信|メッセージ|文章|テキスト|モデル)?を?(?:生成|作成|思考|推論|検討|入力|読み込み|読込|処理|待機|準備|検索|ウェブ検索|web検索)(?:しています|中)"
            r"|考えています|考え中|思考中|推論中|準備中|お待ちください"
            r"|thought\s+for\s+\d+(?:\.\d+)?\s*(?:s|sec|secs|second|seconds|秒)?"
            r"|generating(?:\s+(?:a\s+)?(?:response|answer|reply))?|thinking|reasoning|searching(?:\s+the\s+web)?|loading(?:\s+model)?|please\s+wait|preparing\s+response)"
        )
        _model_badge_pat = (
            r"(?:GPT-[\w.\-]+(?:\s+[\w.\-]+){0,3}"
            r"|Claude(?:\s+[\w.\-]+){0,3}"
            r"|Llama(?:\s+[\w.\-]+){0,3}"
            r"|Mistral(?:\s+[\w.\-]+){0,3}"
            r"|Mixtral(?:\s+[\w.\-]+){0,3}"
            r"|DeepSeek(?:\s+[\w.\-]+){0,3}"
            r"|Gemini(?:\s+[\w.\-]+){0,3}"
            r"|Grok(?:\s+[\w.\-]+){0,2}"
            r"|o[1-9](?:-(?:mini|preview|pro))?"
            r"|Duck\.?ai)"
        )
        _ai_meta_pat = (
            r"(?:(?:はい[、,]\s*)?(?:[^\n。]{0,25}(?:の|に対する|への))?(?:返信文?|リプライ文?|引用文?|DM文?|ダイレクトメッセージ|メッセージ|返信案|リプライ案|引用案|DM案|投稿文|文章|テキスト|回答|下書き)を?(?:作成|生成|用意|提案)(?:いた)?しました[^\n]{0,20}"
            r"|(?:はい[、,]\s*)?(?:作成|生成)(?:いた)?しました"
            r"|(?:いかが(?:でしょうか|ですか)|他にご要望[^\n]{0,25}|調整(?:が|も)?(?:必要|可能)[^\n]{0,20}|修正(?:が|も)?(?:必要|可能)[^\n]{0,20}|書き直し(?:ます|ましょう)か|別の案(?:も|を)(?:作成|提案)[^\n]{0,20}))[。．\.…！!？?：:\s]*"
        )
        header_line_re = re.compile(
            r"^(?:【\s*(?:返信案|リプライ案|引用案|DM案|作成案|回答|出力|メッセージ|案\s*[1１①]?)\s*】"
            r"|\[\s*(?:返信案|リプライ案|引用案|DM案|回答|出力)\s*\]"
            r"|\*\*\s*(?:返信案|リプライ案|引用案|DM案|回答|出力)\s*\*\*"
            r"|" + _model_badge_pat +
            r"|(?:下書き|Draft)(?:\s+(?:コピー|Copy(?:\s*code)?))?"
            r"|(?:コピー(?:する)?|コードをコピー|Copy(?:\s*code)?|plaintext|markdown|text)"
            r"|" + _status_noise_pat + r"[。．\.…・！!：:\s]*"
            r"|" + _ai_meta_pat +
            r"|(?:了解しました|承知しました|かしこまりました|以下(?:が|に|の通り)[^\n。]{0,30})[。！!：:\s]*)$",
            re.IGNORECASE,
        )
        inline_prefix_re = re.compile(
            r"^(?:(?:【\s*(?:返信案|リプライ案|引用案|DM案|回答|出力)\s*】"
            r"|(?:返信案|リプライ案|引用案|DM案|件名|作成案|回答|返信|出力|メッセージ|案\s*[1１①]?|候補\s*[1１①]?|AI|Gemini(?:\s*の回答)?|ChatGPT|Claude|Grok))\s*[:：]?\s*)+"
        )

        lines = [ln.rstrip() for ln in clean.splitlines()]
        while lines:
            top = lines[0].strip()
            if not top:
                lines.pop(0)
                continue
            if header_line_re.match(top):
                lines.pop(0)
                continue
            stripped_top = inline_prefix_re.sub("", top).strip()
            if stripped_top != top:
                if stripped_top:
                    lines[0] = stripped_top
                else:
                    lines.pop(0)
                    continue
            break

        # 末尾の文字数メモやUIコピー/再生成ボタン/生成中ステータス/AIメタ発言を除去
        footer_line_re = re.compile(
            r"^(?:[（(]\s*(?:約\s*)?\d+\s*文字\s*[）)]|※\s*文字数[:：]?.*"
            r"|下書き|Draft|コピー(?:する)?|コードをコピー|Copy(?:\s*code)?"
            r"|" + _status_noise_pat + r"[。．\.…・！!：:\s]*"
            r"|" + _ai_meta_pat +
            r"|再生成|Regenerate|やり直す|Retry|共有|Share|良い回答|悪い回答|Good response|Bad response)$",
            re.IGNORECASE,
        )
        while lines:
            bot = lines[-1].strip()
            if not bot or footer_line_re.match(bot):
                lines.pop()
                continue
            bot_clean = re.sub(r"\s*[（(]\s*(?:約\s*)?\d+\s*文字\s*[）)]\s*$", "", bot).strip()
            lines[-1] = bot_clean
            break

        clean = "\n".join(lines).strip()
        clean = re.sub(r"\n{3,}", "\n\n", clean)

        # 全体を囲む引用符を除去（最大2重まで）
        for _ in range(2):
            for lq, rq in [('"', '"'), ("'", "'"), ("「", "」"), ("『", "』"), ("“", "”")]:
                if clean.startswith(lq) and clean.endswith(rq) and len(clean) >= 2:
                    clean = clean[1:-1].strip()

        if len(clean) > 140:
            head = clean[:140]
            best_end = -1
            for sep in ("。", "！", "!", "？", "?"):
                pos = head.rfind(sep)
                if pos > best_end:
                    best_end = pos
            if best_end >= 55:
                clean = head[:best_end + 1].rstrip()
            else:
                clean = clean[:139].rstrip() + "…"
        return clean


class AIDedicatedWindowManager:
    """
    AI専用ウィンドウ (Profile: browser_profiles/ai_worker) 管理クラス
    アカウントAのウィンドウと分離し、選択したAIエンジンまたは接続URLの画面を即座に起動し、
    Gemini / ChatGPT / Claude / Grok / DeepSeek / Perplexity / Copilot / 任意URL / API連携を統括します。
    """
    _thread_local = threading.local()

    @classmethod
    def _get_state(cls):
        if not hasattr(cls._thread_local, "ai_context"):
            cls._thread_local.ai_context = None
            cls._thread_local.ai_page = None
            cls._thread_local.playwright_ref = None
            cls._thread_local.owned_playwright = None
        return cls._thread_local

    @classmethod
    def _sanitize_exit_state(cls, profile_dir: str):
        if not profile_dir or not os.path.isdir(profile_dir):
            return
        pref_candidates = [
            os.path.join(profile_dir, "Preferences"),
            os.path.join(profile_dir, "Default", "Preferences"),
        ]
        try:
            for entry in os.listdir(profile_dir):
                if entry.startswith("Profile "):
                    pref_candidates.append(os.path.join(profile_dir, entry, "Preferences"))
        except Exception:
            pass
        for pref_path in pref_candidates:
            if not os.path.isfile(pref_path):
                continue
            try:
                with open(pref_path, "r", encoding="utf-8", errors="ignore") as f:
                    raw_txt = f.read()
                if not raw_txt.strip():
                    continue
                data = json.loads(raw_txt)
                if not isinstance(data, dict):
                    continue
                prof_obj = data.get("profile")
                if not isinstance(prof_obj, dict):
                    prof_obj = {}
                    data["profile"] = prof_obj
                if prof_obj.get("exit_type") != "Normal" or prof_obj.get("exited_cleanly") is not True:
                    prof_obj["exit_type"] = "Normal"
                    prof_obj["exited_cleanly"] = True
                    tmp_path = f"{pref_path}.tmp"
                    with open(tmp_path, "w", encoding="utf-8") as f:
                        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
                    os.replace(tmp_path, pref_path)
            except Exception:
                pass

    @classmethod
    def _cleanup_locks(cls, profile_dir: str):
        for lock_name in ["SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"]:
            p = os.path.join(profile_dir, lock_name)
            try:
                if os.path.exists(p) or os.path.islink(p):
                    os.remove(p)
            except Exception:
                pass
        cls._sanitize_exit_state(profile_dir)

    @classmethod
    def _terminate_zombie_browsers(cls, profile_dir: str):
        """AI専用プロファイルを掴んだまま残留しているchrome/msedgeゾンビプロセスを安全に解放"""
        if sys.platform != "win32" or not profile_dir:
            return
        prof_name = os.path.basename(os.path.normpath(profile_dir))
        if not prof_name or not prof_name.startswith("ai_worker"):
            return
        try:
            import subprocess
            ps_cmd = (
                f'Get-CimInstance Win32_Process -Filter "Name=\'chrome.exe\' OR Name=\'msedge.exe\'" '
                f'| Where-Object {{ $_.CommandLine -like \'*{prof_name}*\' }} '
                f'| ForEach-Object {{ Stop-Process -Id $_.ProcessId -Force }}'
            )
            cflags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
            subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_cmd],
                capture_output=True,
                timeout=3,
                creationflags=cflags,
            )
        except Exception:
            pass

    @classmethod
    def _render_standby_card(cls, ai_page, eng: str, connection_url: str = ""):
        try:
            mode_info = f"接続先: {connection_url}" if connection_url else "高速API / ローカルLLM 接続待機中"
            html = f"""<html><body style='font-family:Meiryo,sans-serif;padding:28px;background:#0f172a;color:#f8fafc;'>
            <div style='max-width:640px;margin:20px auto;background:#1e293b;border:2px solid #6366f1;border-radius:14px;padding:24px;'>
              <h2 style='margin:0 0 8px 0;color:#a5b4fc;'>🪟 AI専用ウィンドウ 準備完了 ({eng})</h2>
              <p style='margin:0 0 12px 0;color:#cbd5e1;font-size:14px;'>{mode_info.replace('<','&lt;')}</p>
              <p style='margin:0;color:#94a3b8;font-size:13px;'>ターゲットポスト取得後に自動生成を実行し、このウィンドウとクリップボードへ結果を反映します。</p>
            </div></body></html>"""
            ai_page.set_content(html)
        except Exception:
            pass

    @classmethod
    def get_open_tab_map(cls, caller_page=None) -> dict[str, str]:
        """
        AI専用ウィンドウ (st.ai_context) やブラウザ内で現在開いている AI タブを {engine: url} で返す。
        ログイン画面URLにいるタブは除外し、グループ②「開いているタブのみ対象」判定に使う。
        """
        st = cls._get_state()
        pages_to_scan = []
        seen_ids = set()
        if getattr(st, "ai_context", None) is not None:
            try:
                for p in list(st.ai_context.pages or []):
                    if id(p) not in seen_ids:
                        seen_ids.add(id(p))
                        pages_to_scan.append(p)
            except Exception:
                pass
        if caller_page is not None:
            try:
                ctx = getattr(caller_page, "context", None)
                if ctx is not None:
                    for p in list(ctx.pages or []):
                        if id(p) not in seen_ids:
                            seen_ids.add(id(p))
                            pages_to_scan.append(p)
            except Exception:
                pass

        login_parts = ("accounts.google.com", "auth.openai.com", "claude.ai/login", "/i/flow/login", "login.live.com", "login.microsoftonline.com", "/login", "/signin", "sign_in")
        found: dict[str, str] = {}
        for p in pages_to_scan:
            try:
                if p is None or p.is_closed():
                    continue
                u = str(p.url or "").strip()
                if not u or u.startswith(("about:blank", "data:")):
                    continue
                low_u = u.lower()
                if any(lp in low_u for lp in login_parts):
                    continue
                det = AIGenerator.detect_engine_from_url(u)
                if det and det not in found:
                    found[det] = u
            except Exception:
                continue
        return found

    @classmethod
    def find_open_tab_page(cls, eff_eng: str, caller_page=None):
        """指定エンジンの開いているタブ (Page) があればそれを返す（ログイン画面は除外）"""
        st = cls._get_state()
        target_eng = AIGenerator.normalize_engine(eff_eng)
        pages_to_scan = []
        seen_ids = set()
        if getattr(st, "ai_context", None) is not None:
            try:
                for p in list(st.ai_context.pages or []):
                    if id(p) not in seen_ids:
                        seen_ids.add(id(p))
                        pages_to_scan.append(p)
            except Exception:
                pass
        if caller_page is not None:
            try:
                ctx = getattr(caller_page, "context", None)
                if ctx is not None:
                    for p in list(ctx.pages or []):
                        if id(p) not in seen_ids:
                            seen_ids.add(id(p))
                            pages_to_scan.append(p)
            except Exception:
                pass
        login_parts = ("accounts.google.com", "auth.openai.com", "claude.ai/login", "/i/flow/login", "login.live.com", "login.microsoftonline.com", "/login", "/signin", "sign_in")
        for p in pages_to_scan:
            try:
                if p is None or p.is_closed():
                    continue
                u = str(p.url or "").strip()
                if not u or any(lp in u.lower() for lp in login_parts):
                    continue
                if AIGenerator.detect_engine_from_url(u) == target_eng:
                    return p
            except Exception:
                continue
        return None

    @classmethod
    def get_or_create_ai_page(
        cls,
        playwright,
        headless: bool = False,
        base_dir: str = ".",
        initial_engine: str = "gemini",
        has_api_key: bool = False,
        slot_id: int = 1,
        connection_url: str = "",
        prefer_open_tab: bool = False,
        caller_page=None,
    ):
        """AI専用プロファイル (browser_profiles/ai_worker) を起動し、指定エンジン/接続URLの画面を即座に開く"""
        st = cls._get_state()
        eff_eng, target_url = AIGenerator.resolve_engine_and_url(initial_engine, connection_url)
        use_web_ui = bool(target_url) and (
            AIGenerator.is_web_url(connection_url)
            or not has_api_key
            or eff_eng in AIGenerator.WEB_ONLY_ENGINES
        )

        # browser_ctrl.close() 等で別Playwrightインスタンスへ切り替わった場合は古いコンテキスト参照をクリア
        if playwright is not None and getattr(st, "playwright_ref", None) is not None and st.playwright_ref is not playwright:
            st.ai_page = None
            st.ai_context = None

        if playwright is None:
            if getattr(st, "owned_playwright", None) is None:
                from playwright.sync_api import sync_playwright
                st.owned_playwright = sync_playwright().start()
            playwright = st.owned_playwright

        if prefer_open_tab and use_web_ui:
            existing_tab = cls.find_open_tab_page(eff_eng, caller_page=caller_page)
            if existing_tab is not None:
                try:
                    existing_tab.bring_to_front()
                except Exception:
                    pass
                return existing_tab

        if st.ai_page is not None:
            is_alive = False
            try:
                is_alive = not st.ai_page.is_closed()
            except Exception:
                is_alive = False
            if is_alive:
                if use_web_ui and target_url:
                    try:
                        cur_url = st.ai_page.url or ""
                        cur_host = urlparse(cur_url).netloc.lower()
                        tgt_host = urlparse(target_url).netloc.lower()
                        if not cur_url or cur_url.startswith("about:blank") or cur_url.startswith("data:") or (tgt_host and tgt_host not in cur_host):
                            print(f"🌐 [AI専用ウィンドウ] {eff_eng} ({target_url}) を開いています...")
                            st.ai_page.goto(target_url, timeout=35000, wait_until="domcontentloaded")
                    except Exception as nav_e:
                        print(f"   ⚠️ AI専用ウィンドウページ遷移通知: {nav_e}")
                return st.ai_page
            st.ai_page = None
            st.ai_context = None

        prof_name = "ai_worker" if slot_id <= 1 else f"ai_worker_{slot_id}"
        ai_profile_dir = os.path.join(base_dir, "browser_profiles", prof_name)
        legacy_dir = os.path.join(base_dir, "profiles", prof_name)
        if not os.path.exists(ai_profile_dir) and os.path.exists(legacy_dir):
            ai_profile_dir = legacy_dir
        os.makedirs(ai_profile_dir, exist_ok=True)
        cls._terminate_zombie_browsers(ai_profile_dir)
        cls._cleanup_locks(ai_profile_dir)

        launch_args = [
            "--disable-blink-features=AutomationControlled",
            "--enable-features=PromptAPIForGeminiNano,OptimizationGuideModelDownloading",
            "--disable-backgrounding-occluded-windows",
            "--disable-renderer-backgrounding",
            "--disable-background-timer-throttling",
            "--no-first-run",
            "--no-default-browser-check",
            "--hide-crash-restore-bubble",
            "--disable-session-crashed-bubble",
            "--disable-infobars",
            "--window-position=80,60",
        ]

        candidates = [
            ("Google Chrome (channel='chrome')", {"channel": "chrome"}),
            ("Microsoft Edge (channel='msedge')", {"channel": "msedge"}),
            ("Playwright Chromium (同梱)", {}),
        ]

        last_err = None
        for label, extra in candidates:
            try:
                cls._cleanup_locks(ai_profile_dir)
                print(f"🪟 [AI専用ウィンドウ] {label} で起動試行中 (プロファイル: {prof_name} / エンジン: {eff_eng})...")
                st.ai_context = playwright.chromium.launch_persistent_context(
                    user_data_dir=ai_profile_dir,
                    headless=headless,
                    args=launch_args,
                    ignore_default_args=["--enable-automation"],
                    viewport={"width": 1020, "height": 780},
                    **extra
                )
                st.playwright_ref = playwright
                print(f"   ✅ AI専用ウィンドウの起動に成功しました！ ({label})")
                break
            except Exception as le:
                last_err = le
                print(f"   ⚠️ AI専用ウィンドウ起動スキップ ({label}): {le}")
                cls._terminate_zombie_browsers(ai_profile_dir)
                cls._cleanup_locks(ai_profile_dir)
                continue

        if st.ai_context is None:
            raise RuntimeError(f"AI専用ウィンドウの起動に失敗しました: {last_err}")

        try:
            st.ai_context.grant_permissions(["clipboard-read", "clipboard-write"])
        except Exception:
            pass

        if st.ai_context.pages:
            st.ai_page = st.ai_context.pages[0]
        else:
            st.ai_page = st.ai_context.new_page()

        try:
            st.ai_page.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        except Exception:
            pass

        # 選択されたAIエンジン・接続URLを即座に開く
        try:
            cur_url = st.ai_page.url or ""
            if use_web_ui and target_url:
                cur_host = urlparse(cur_url).netloc.lower()
                tgt_host = urlparse(target_url).netloc.lower()
                if not cur_url or cur_url == "about:blank" or (tgt_host and tgt_host not in cur_host):
                    print(f"🌐 [AI専用ウィンドウ] {eff_eng} ({target_url}) を開いています...")
                    st.ai_page.goto(target_url, timeout=35000, wait_until="domcontentloaded")
            elif not cur_url or cur_url == "about:blank":
                cls._render_standby_card(st.ai_page, eff_eng, connection_url if AIGenerator.is_local_url(connection_url) else "")
        except Exception as nav_e:
            print(f"   ⚠️ AI専用ウィンドウ初期ページ遷移通知: {nav_e}")

        return st.ai_page

    @classmethod
    def close_ai_window(cls):
        """AI専用ウィンドウを安全に閉じる（プロファイル・ログイン状態保存）"""
        st = cls._get_state()
        st.closing = True
        try:
            if st.ai_page is not None:
                try:
                    st.ai_page.unroute_all(behavior="ignoreErrors")
                except Exception:
                    pass
            if st.ai_context is not None:
                try:
                    st.ai_context.unroute_all(behavior="ignoreErrors")
                except Exception:
                    pass
                try:
                    for ap in list(st.ai_context.pages or ()):
                        try:
                            ap.unroute_all(behavior="ignoreErrors")
                        except Exception:
                            pass
                except Exception:
                    pass
                try:
                    time.sleep(0.1)
                except Exception:
                    pass
                st.ai_context.close()
        except Exception:
            pass
        try:
            if getattr(st, "owned_playwright", None) is not None:
                st.owned_playwright.stop()
        except Exception:
            pass
        finally:
            st.closing = False
            st.ai_page = None
            st.ai_context = None
            st.playwright_ref = None
            st.owned_playwright = None

    @classmethod
    def _find_visible_input(cls, page, selectors: list[str]):
        for sel in selectors:
            try:
                loc = page.locator(sel)
                cnt = loc.count()
                for i in range(min(cnt, 6)):
                    el = loc.nth(i)
                    if el.is_visible():
                        return el
            except Exception:
                continue
        return None

    @classmethod
    def _wait_for_input_or_login(
        cls,
        ai_page,
        input_selectors: list[str],
        service_label: str,
        target_url: str,
        login_markers: list[str],
        new_chat_selectors: list[str] = None
    ):
        cur_url = ai_page.url or ""
        tgt_host = urlparse(target_url).netloc.lower()
        cur_host = urlparse(cur_url).netloc.lower()
        if not cur_url or cur_url == "about:blank" or (tgt_host and tgt_host not in cur_host):
            print(f"🌐 [AI専用ウィンドウ] {service_label} ({target_url}) へ移動します...")
            ai_page.goto(target_url, timeout=35000, wait_until="domcontentloaded")
            time.sleep(2.5)
        elif new_chat_selectors:
            clicked_new_chat = False
            for nsel in new_chat_selectors:
                try:
                    nbtn = ai_page.locator(nsel)
                    cnt_n = min(nbtn.count(), 4)
                    for nidx in range(cnt_n):
                        cand_n = nbtn.nth(nidx)
                        if cand_n.is_visible():
                            cand_n.click(timeout=2500)
                            time.sleep(1.5)
                            clicked_new_chat = True
                            break
                    if clicked_new_chat:
                        break
                except Exception:
                    continue
            if not clicked_new_chat and not login_markers and target_url:
                try:
                    ai_page.goto(target_url, timeout=35000, wait_until="domcontentloaded")
                    time.sleep(2.0)
                except Exception:
                    pass

        input_el = None
        login_notified = False
        max_wait_sec = float(getattr(cls._get_state(), "web_login_wait_sec", None) or 180.0)
        wait_start = time.time()
        while time.time() - wait_start < max_wait_sec:
            input_el = cls._find_visible_input(ai_page, input_selectors)
            if input_el is not None:
                return input_el
            if not login_notified:
                cur = (ai_page.url or "").lower()
                try:
                    body_txt = ai_page.inner_text("body")[:600]
                except Exception:
                    body_txt = ""
                if any(m in cur for m in login_markers) or any(w in body_txt for w in ["ログイン", "Sign in", "Log in", "アカウントを作成", "Continue with"]):
                    print(f"🔑 【AI専用ウィンドウ】{service_label} を使用するため開いたブラウザでログインしてください。")
                    print("   👉 ログイン完了後、プロファイルに保存され自動で文章生成を再開します（最大180秒待機）...")
                    login_notified = True
            time.sleep(1.5)
        return None

    @classmethod
    def _normalize_multiline_prompt(cls, prompt: str) -> str:
        """プロンプト内の改行構造を保ったまま余分な連続空行のみ整理"""
        text = (prompt or "").replace("\r\n", "\n").replace("\r", "\n").strip()
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text

    @classmethod
    def _input_multiline_prompt(cls, ai_page, input_el, prompt: str) -> str:
        """
        改行を保持したままWeb AI入力欄へ安全に貼り付け/入力する。
        - <textarea>系: fill() で改行(\n)ごと一括セット（誤送信なし・高速）
        - contenteditable系 (Gemini/ChatGPT/Claude等): 行ごとに insert_text + Shift+Enter で改行を忠実再現
        """
        normalized_prompt = cls._normalize_multiline_prompt(prompt)
        input_el.click(timeout=4000)
        time.sleep(0.25)
        try:
            ai_page.keyboard.press("Control+A")
            ai_page.keyboard.press("Backspace")
            time.sleep(0.1)
        except Exception:
            pass

        is_textarea = False
        try:
            is_textarea = bool(input_el.evaluate("(el) => !!el && el.tagName === 'TEXTAREA'"))
        except Exception:
            is_textarea = False

        if is_textarea:
            try:
                input_el.fill(normalized_prompt)
                time.sleep(0.2)
                val = input_el.input_value()
                if val and "\n" in normalized_prompt and "\n" in val:
                    return normalized_prompt
                if val and "\n" not in normalized_prompt:
                    return normalized_prompt
            except Exception:
                pass

        # contenteditable または textarea のフォールバック: Shift+Enter + insert_text で改行を維持
        try:
            input_el.click(timeout=3000)
            ai_page.keyboard.press("Control+A")
            ai_page.keyboard.press("Backspace")
        except Exception:
            pass

        lines = normalized_prompt.split("\n")
        typed_ok = True
        try:
            for idx, line in enumerate(lines):
                if idx > 0:
                    ai_page.keyboard.press("Shift+Enter")
                if line:
                    ai_page.keyboard.insert_text(line)
        except Exception:
            typed_ok = False

        # 万一空になっていた場合の最終フォールバック
        try:
            cur_val = input_el.evaluate(
                "(el) => el ? (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT' ? (el.value || '') : (el.innerText || el.textContent || '')) : ''"
            )
            if not typed_ok or not (cur_val or "").strip():
                input_el.fill(normalized_prompt)
        except Exception:
            if not typed_ok:
                try:
                    input_el.fill(normalized_prompt)
                except Exception:
                    pass

        return normalized_prompt

    @classmethod
    def _is_inside_user_bubble(cls, el) -> bool:
        """要素または祖先要素がユーザー発言（送信プロンプト）バブルまたは入力欄か判定する"""
        try:
            return bool(el.evaluate("""(node) => {
                let cur = node;
                while (cur && cur.nodeType === 1) {
                    const role = (cur.getAttribute('data-message-author-role') || cur.getAttribute('data-author') || '').toLowerCase();
                    if (role === 'user' || role === 'human') return true;
                    const turn = (cur.getAttribute('data-turn') || cur.getAttribute('data-role') || '').toLowerCase();
                    if (turn === 'user' || turn === 'human') return true;
                    const tid = (cur.getAttribute('data-testid') || '').toLowerCase();
                    if (tid.includes('user-message') || tid.includes('user_message') || tid.includes('user-prompt') || tid === 'user' || tid.startsWith('user-')) return true;
                    const id = (cur.getAttribute('id') || '').toLowerCase();
                    if (id.includes('-user-message') || id.includes('user-message') || id.includes('user_message') || id.startsWith('user-')) return true;
                    const cls = (typeof cur.className === 'string' ? cur.className : '').toLowerCase();
                    if (cls.includes('user-message') || cls.includes('user_message') || cls.includes('usermessage') || cls.includes('user-bubble') || cls.includes('from-user')) return true;
                    const al = (cur.getAttribute('aria-label') || '').toLowerCase();
                    if (al.includes('your message') || al.includes('user message') || al.includes('あなたのメッセージ') || al.includes('自分のメッセージ')) return true;
                    if (cur.tagName === 'TEXTAREA' || cur.tagName === 'INPUT') return true;
                    cur = cur.parentElement;
                }
                return false;
            }"""))
        except Exception:
            return False

    @classmethod
    def _try_copy_latest_output(
        cls,
        ai_page,
        prompt_ws: str,
        prev_copy_counts: dict,
        card_copy_selectors: list[str],
        is_loading_fn,
        prompt_text: str = "",
    ) -> str:
        """出力完了後にカード等の「コピー」ボタンをクリックしてクリップボードから本文を取得する"""
        if not card_copy_selectors:
            return ""
        eff_prompt = prompt_text or prompt_ws
        sentinel = "__XAUTO_CLIP_WAIT__"
        for require_new in (True, False):
            for csel in card_copy_selectors:
                try:
                    loc = ai_page.locator(csel)
                    cnt = loc.count()
                    if cnt <= 0:
                        continue
                    prev_cnt = prev_copy_counts.get(csel, 0)
                    if require_new and cnt <= prev_cnt:
                        continue
                    start_idx = cnt - 1
                    min_idx = prev_cnt if require_new else 0
                    for idx in range(start_idx, min_idx - 1, -1):
                        btn = loc.nth(idx)
                        try:
                            if not btn.is_visible() or not btn.is_enabled():
                                continue
                            if cls._is_inside_user_bubble(btn):
                                continue
                            try:
                                ai_page.evaluate(
                                    "(val) => { try { return navigator.clipboard && navigator.clipboard.writeText(val); } catch(e) {} }",
                                    sentinel,
                                )
                            except Exception:
                                pass
                            try:
                                btn.scroll_into_view_if_needed(timeout=1500)
                            except Exception:
                                pass
                            btn.click(timeout=2500)
                            time.sleep(0.25)
                            clip_txt = ai_page.evaluate(
                                "async () => { try { return await navigator.clipboard.readText(); } catch(e) { return ''; } }"
                            )
                            if clip_txt and clip_txt != sentinel:
                                raw_clip = str(clip_txt).strip()
                                if AIGenerator.is_prompt_echo(raw_clip, eff_prompt):
                                    continue
                                clean_clip = AIGenerator._sanitize_output(raw_clip)
                                if AIGenerator.is_prompt_echo(clean_clip, eff_prompt):
                                    continue
                                is_skip_clip, skip_reason_clip = AIGenerator.detect_skip_response(raw_clip, clean_clip)
                                if is_skip_clip:
                                    return f"{AIGenerator.SKIP_SIGNAL_PREFIX}{skip_reason_clip}"
                                is_ref_clip, ref_reason_clip = AIGenerator.detect_ai_refusal_response(raw_clip, clean_clip)
                                if is_ref_clip:
                                    return f"{AIGenerator.SKIP_SIGNAL_PREFIX}{ref_reason_clip}"
                                is_ng_clip, ng_hit_clip = AIGenerator.detect_ai_output_ng_word(raw_clip, clean_clip)
                                if is_ng_clip:
                                    return f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI出力NG語句「{ng_hit_clip}」検知のためスキップ"
                                if clean_clip and not is_loading_fn(clean_clip):
                                    return clean_clip
                        except Exception:
                            continue
                except Exception:
                    continue
        return ""

    @classmethod
    def _detect_streaming_active(cls, ai_page, stop_selectors: list[str]) -> bool:
        """停止ボタンや生成中スピナー(aria-busy等)が表示されているか確認"""
        for stsel in (stop_selectors or []):
            try:
                loc = ai_page.locator(stsel)
                cnt = min(loc.count(), 4)
                for idx in range(cnt):
                    if loc.nth(idx).is_visible():
                        return True
            except Exception:
                pass
        for gen_sel in (
            'main [aria-busy="true"]',
            '[role="main"] [aria-busy="true"]',
            'main [role="progressbar"]',
            'button[aria-label*="Stop generating" i]',
            'button[aria-label*="生成を停止"]',
            'button[aria-label*="回答を停止"]',
        ):
            try:
                loc = ai_page.locator(gen_sel)
                cnt = min(loc.count(), 3)
                for idx in range(cnt):
                    if loc.nth(idx).is_visible():
                        return True
            except Exception:
                pass
        return False

    @classmethod
    def _read_input_value(cls, input_el) -> str:
        try:
            return str(input_el.evaluate(
                "(el) => el ? (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT' ? (el.value || '') : (el.innerText || el.textContent || '')) : ''"
            ) or "").strip()
        except Exception:
            return ""

    @classmethod
    def _submit_and_stream_response(
        cls,
        ai_page,
        input_el,
        prompt: str,
        resp_selectors: list[str],
        send_selectors: list[str],
        stop_selectors: list[str],
        service_label: str,
        timeout_sec: float = 80.0,
        completion_selectors: list[str] = None,
        card_copy_selectors: list[str] = None,
        prefer_copy_card: bool = False,
    ) -> Tuple[bool, str]:
        try:
            ai_page.bring_to_front()
        except Exception:
            pass

        prev_counts = {}
        prev_last_texts = {}
        prev_tail_sets = {}
        for rsel in resp_selectors:
            try:
                loc = ai_page.locator(rsel)
                cnt = loc.count()
                prev_counts[rsel] = cnt
                prev_last_texts[rsel] = loc.last.inner_text().strip() if cnt > 0 else ""
                tail = set()
                for idx in range(max(0, cnt - 4), cnt):
                    try:
                        t = loc.nth(idx).inner_text().strip()
                        if t:
                            tail.add(t)
                    except Exception:
                        pass
                prev_tail_sets[rsel] = tail
            except Exception:
                prev_counts[rsel] = 0
                prev_last_texts[rsel] = ""
                prev_tail_sets[rsel] = set()

        prev_comp_counts = {}
        for csel in (completion_selectors or []):
            try:
                prev_comp_counts[csel] = ai_page.locator(csel).count()
            except Exception:
                prev_comp_counts[csel] = 0

        prev_copy_counts = {}
        for csel in (card_copy_selectors or []):
            try:
                prev_copy_counts[csel] = ai_page.locator(csel).count()
            except Exception:
                prev_copy_counts[csel] = 0

        normalized_prompt = cls._input_multiline_prompt(ai_page, input_el, prompt)
        prompt_ws = " ".join(normalized_prompt.split())
        prompt_head_ws = prompt_ws[:min(20, len(prompt_ws))]
        time.sleep(0.5)

        def _is_prompt_still_unsent() -> bool:
            if cls._detect_streaming_active(ai_page, stop_selectors):
                return False
            cur_in = " ".join(cls._read_input_value(input_el).split())
            if not cur_in:
                return False
            if prompt_head_ws:
                return prompt_head_ws in cur_in
            return len(cur_in) >= min(12, len(prompt_ws))

        def _is_usable_send_btn(btn) -> bool:
            try:
                if not btn.is_visible() or not btn.is_enabled():
                    return False
                return bool(btn.evaluate("""(el) => {
                    if (!el) return false;
                    if (el.disabled) return false;
                    const ad = (el.getAttribute('aria-disabled') || '').toLowerCase();
                    if (ad === 'true') return false;
                    const cs = window.getComputedStyle(el);
                    if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || cs.pointerEvents === 'none') return false;
                    const al = ((el.getAttribute('aria-label') || '') + ' ' + (el.getAttribute('title') || '') + ' ' + (el.innerText || '')).toLowerCase();
                    if (/stop|停止|中断|cancel|microphone|音声|マイク|attach|添付|upload|アップロード/.test(al) && !/send|submit|送信|送る/.test(al)) return false;
                    const r = el.getBoundingClientRect();
                    return r.width > 4 && r.height > 4;
                }"""))
            except Exception:
                return False

        def _click_btn_with_mouse_fallback(btn, use_force: bool = False) -> bool:
            try:
                btn.scroll_into_view_if_needed(timeout=1500)
            except Exception:
                pass
            clicked = False
            try:
                btn.click(timeout=2800, force=use_force)
                clicked = True
            except Exception:
                clicked = False
            if not clicked or use_force:
                try:
                    box = btn.bounding_box()
                    if box and box.get("width", 0) > 2 and box.get("height", 0) > 2:
                        ai_page.mouse.click(box["x"] + box["width"] / 2.0, box["y"] + box["height"] / 2.0)
                        clicked = True
                except Exception:
                    pass
            if not clicked:
                try:
                    btn.evaluate("(el) => { try { el.click(); } catch(e) {} }")
                    clicked = True
                except Exception:
                    pass
            return clicked

        def _try_trigger_send(wait_btn_sec: float = 2.2, use_force: bool = False) -> bool:
            send_deadline = time.time() + wait_btn_sec
            while time.time() < send_deadline:
                for ssel in send_selectors:
                    try:
                        sbtn = ai_page.locator(ssel)
                        cnt = min(sbtn.count(), 5)
                        for idx in range(cnt):
                            btn = sbtn.nth(idx)
                            if _is_usable_send_btn(btn):
                                if _click_btn_with_mouse_fallback(btn, use_force=use_force):
                                    return True
                    except Exception:
                        continue
                time.sleep(0.25)
            return False

        def _try_composer_geometry_send() -> bool:
            """入力欄を内包するコンポーザー枠の右下にある送信ボタン(↑等)をDOM構造から特定してクリック"""
            try:
                cand = input_el.evaluate("""(el) => {
                    if (!el) return null;
                    const inRect = el.getBoundingClientRect();
                    let cur = el.parentElement;
                    let bestContainer = null;
                    for (let depth = 0; depth < 8 && cur; depth++) {
                        const tag = (cur.tagName || '').toUpperCase();
                        if (tag === 'BODY' || tag === 'HTML' || tag === 'MAIN') break;
                        const r = cur.getBoundingClientRect();
                        const btns = cur.querySelectorAll('button, [role="button"], input[type="submit"]');
                        if (r.width >= 200 && r.height >= 40 && r.height <= Math.max(780, inRect.height + 240) && btns.length >= 1) {
                            bestContainer = cur;
                            if (btns.length >= 2) break;
                        }
                        cur = cur.parentElement;
                    }
                    if (!bestContainer) bestContainer = el.parentElement || document.body;
                    const cRect = bestContainer.getBoundingClientRect();
                    const allBtns = Array.from(bestContainer.querySelectorAll('button, [role="button"], input[type="submit"]'));
                    let bestBtn = null;
                    let bestScore = -1e9;
                    for (const b of allBtns) {
                        if (el.contains(b)) continue;
                        if (b.disabled) continue;
                        if ((b.getAttribute('aria-disabled') || '').toLowerCase() === 'true') continue;
                        if (b.getAttribute('aria-haspopup')) continue;
                        const cs = window.getComputedStyle(b);
                        if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || cs.pointerEvents === 'none' || parseFloat(cs.opacity || '1') <= 0.05) continue;
                        const r = b.getBoundingClientRect();
                        if (r.width < 12 || r.height < 12 || r.width > 180 || r.height > 90) continue;
                        const txt = (b.innerText || b.textContent || '').trim();
                        const al = ((b.getAttribute('aria-label') || '') + ' ' + (b.getAttribute('title') || '') + ' ' + (b.getAttribute('mattooltip') || '') + ' ' + (b.getAttribute('data-testid') || '') + ' ' + (typeof b.className === 'string' ? b.className : '')).toLowerCase();
                        const iconTxt = Array.from(b.querySelectorAll('mat-icon, svg, span')).map(x => ((x.getAttribute('fonticon') || '') + ' ' + (x.getAttribute('data-mat-icon-name') || '') + ' ' + (x.textContent || ''))).join(' ').toLowerCase();
                        const meta = (al + ' ' + iconTxt + ' ' + txt.toLowerCase());
                        if (/mic|voice|audio|マイク|音声|attach|upload|add_circle|plus|追加|添付|画像|mode|自動モード|model|モデル|expand|fullscreen|拡大|close|閉じる|copy|コピー|stop|停止|cancel|中断/.test(meta) && !/send|submit|送信|送る/.test(meta)) continue;
                        if (txt.length > 8 && !/送信|send|submit|run|生成|実行/i.test(txt)) continue;

                        let score = 0;
                        // 右下にあるボタンほど送信ボタンの可能性が高い
                        score += (r.right - cRect.left) * 0.5;
                        score += (r.bottom >= inRect.top ? 120 : 0);
                        if (!txt && (b.querySelector('svg, mat-icon') || b.type === 'submit')) score += 150;
                        if (b.type === 'submit') score += 220;
                        if (/send|submit|arrow_upward|north|送信|送る/.test(meta)) score += 400;
                        const bg = (cs.backgroundColor || '').toLowerCase();
                        if (bg && bg !== 'rgba(0, 0, 0, 0)' && bg !== 'transparent') score += 160;
                        if (score > bestScore) {
                            bestScore = score;
                            bestBtn = b;
                        }
                    }
                    if (!bestBtn) return null;
                    bestBtn.scrollIntoView({ block: 'center', inline: 'nearest' });
                    const br = bestBtn.getBoundingClientRect();
                    return { cx: br.left + br.width / 2.0, cy: br.top + br.height / 2.0 };
                }""")
                if cand and isinstance(cand, dict) and cand.get("cx") is not None:
                    ai_page.mouse.click(float(cand["cx"]), float(cand["cy"]))
                    return True
            except Exception:
                pass
            return False

        def _focus_end_and_press_keys():
            try:
                input_el.evaluate("""(el) => {
                    try {
                        el.focus();
                        if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') {
                            const n = (el.value || '').length;
                            el.setSelectionRange(n, n);
                        } else if (window.getSelection && document.createRange) {
                            const range = document.createRange();
                            range.selectNodeContents(el);
                            range.collapse(false);
                            const sel = window.getSelection();
                            sel.removeAllRanges();
                            sel.addRange(range);
                        }
                    } catch(e) {}
                }""")
            except Exception:
                try:
                    input_el.click(timeout=1500)
                except Exception:
                    pass
            for key_combo in ("Enter", "Control+Enter"):
                try:
                    ai_page.keyboard.press(key_combo)
                except Exception:
                    pass
                time.sleep(0.55)
                if not _is_prompt_still_unsent():
                    return True
            return False

        # 送信ステップ1: 明示的セレクタで送信クリック
        _try_trigger_send(wait_btn_sec=2.0, use_force=False)
        time.sleep(0.75)

        # 送信ステップ2: 未送信ならコンポーザー右下の送信アイコン(↑等)を座標クリック
        if _is_prompt_still_unsent():
            _try_composer_geometry_send()
            time.sleep(0.75)

        # 送信ステップ3: まだ未送信なら強制クリック + 末尾フォーカス Enter / Control+Enter + 再座標クリック
        if _is_prompt_still_unsent():
            _try_trigger_send(wait_btn_sec=1.4, use_force=True)
            time.sleep(0.6)
        if _is_prompt_still_unsent():
            _focus_end_and_press_keys()
        if _is_prompt_still_unsent():
            _try_composer_geometry_send()
            time.sleep(0.5)

        def _is_loading_placeholder(val: str) -> bool:
            return AIGenerator.is_loading_placeholder(val)

        def _is_generic_fallback_selector(sel: str) -> bool:
            s = (sel or "").lower()
            if any(k in s for k in ("assistant", "model-response", "grokmessage", "ai-message", "ds-markdown", "font-claude")):
                return False
            return any(k in s for k in ('dir="auto"', ".prose", ".markdown", "article", "main p", "message-content", "chat-message"))

        print(f"   🤖 [AI専用ウィンドウ] {service_label} でリプライ/引用文を生成中（本文出力完了を確認するまで待機します）...")
        eff_timeout = float(getattr(cls._get_state(), "web_stream_timeout_sec", None) or timeout_sec)
        hard_cap = eff_timeout + 40.0
        gen_start = time.time()
        last_txt = ""
        last_change_ts = 0.0
        last_activity_ts = 0.0
        last_is_streaming = False
        stable_ticks = 0
        grace_logged = False

        while True:
            now_ts = time.time()
            elapsed = now_ts - gen_start
            if elapsed >= hard_cap:
                break
            if elapsed >= eff_timeout:
                still_working = (
                    last_is_streaming
                    or (now_ts - last_activity_ts) < 8.0
                )
                if not still_working:
                    break
                if not grace_logged:
                    print(f"   ⏳ [AI専用ウィンドウ] {service_label} がまだ生成中のため、本文出力完了まで追加待機します...")
                    grace_logged = True

            time.sleep(0.8)
            cur_txt = ""
            high_prio_loading = False
            for rsel in resp_selectors:
                is_generic = _is_generic_fallback_selector(rsel)
                if high_prio_loading and is_generic:
                    continue
                try:
                    loc = ai_page.locator(rsel)
                    cnt = loc.count()
                    prev_cnt = prev_counts.get(rsel, 0)
                    prev_last = prev_last_texts.get(rsel, "")
                    tail_set = prev_tail_sets.get(rsel, set())
                    if cnt > prev_cnt:
                        for idx in range(cnt - 1, max(-1, cnt - 5), -1):
                            el = loc.nth(idx)
                            if cls._is_inside_user_bubble(el):
                                continue
                            try:
                                candidate = el.inner_text().strip()
                            except Exception:
                                continue
                            if not candidate:
                                continue
                            if AIGenerator.is_prompt_echo(candidate, normalized_prompt):
                                continue
                            if idx < cnt - 1 and candidate in tail_set:
                                continue
                            if idx == cnt - 1 and prev_last and candidate == prev_last:
                                continue
                            cleaned_cand = AIGenerator._sanitize_output(candidate)
                            if AIGenerator.is_prompt_echo(cleaned_cand, normalized_prompt):
                                continue
                            is_skip_cand, _ = AIGenerator.detect_skip_response(candidate, cleaned_cand)
                            if is_skip_cand:
                                cur_txt = candidate
                                break
                            if _is_loading_placeholder(cleaned_cand):
                                if not is_generic:
                                    high_prio_loading = True
                                continue
                            if cleaned_cand:
                                cur_txt = candidate
                                break
                        if cur_txt:
                            break
                    elif cnt > 0:
                        el = loc.last
                        if not cls._is_inside_user_bubble(el):
                            candidate = el.inner_text().strip()
                            if candidate and candidate != prev_last and not AIGenerator.is_prompt_echo(candidate, normalized_prompt):
                                cleaned_cand = AIGenerator._sanitize_output(candidate)
                                if not AIGenerator.is_prompt_echo(cleaned_cand, normalized_prompt):
                                    is_skip_cand, _ = AIGenerator.detect_skip_response(candidate, cleaned_cand)
                                    if is_skip_cand:
                                        cur_txt = candidate
                                        break
                                    if _is_loading_placeholder(cleaned_cand):
                                        if not is_generic:
                                            high_prio_loading = True
                                    elif cleaned_cand:
                                        cur_txt = candidate
                                        break
                except Exception:
                    continue

            is_streaming = cls._detect_streaming_active(ai_page, stop_selectors)
            last_is_streaming = is_streaming
            if is_streaming:
                last_activity_ts = time.time()

            if cur_txt:
                explicit_completion_ui = False
                if completion_selectors:
                    for csel in completion_selectors:
                        try:
                            cloc = ai_page.locator(csel)
                            ccnt = cloc.count()
                            prev_cc = prev_comp_counts.get(csel, 0)
                            if ccnt > prev_cc:
                                for cidx in range(ccnt - 1, prev_cc - 1, -1):
                                    cbtn = cloc.nth(cidx)
                                    if cbtn.is_visible() and not cls._is_inside_user_bubble(cbtn):
                                        explicit_completion_ui = True
                                        break
                            if explicit_completion_ui:
                                break
                        except Exception:
                            pass

                if cur_txt != last_txt:
                    stable_ticks = 0
                    last_txt = cur_txt
                    last_change_ts = time.time()
                    last_activity_ts = last_change_ts
                elif is_streaming or high_prio_loading:
                    stable_ticks = 0
                else:
                    stable_ticks += 1
                    quiet_elapsed = time.time() - last_change_ts
                    required_ticks = 2 if explicit_completion_ui else 4
                    required_quiet_sec = 1.8 if explicit_completion_ui else 3.2
                    if stable_ticks >= required_ticks and quiet_elapsed >= required_quiet_sec:
                        if prefer_copy_card and card_copy_selectors:
                            copied_out = cls._try_copy_latest_output(
                                ai_page, prompt_ws, prev_copy_counts, card_copy_selectors, _is_loading_placeholder,
                                prompt_text=normalized_prompt,
                            )
                            if copied_out:
                                if AIGenerator.is_skip_token_prefix(copied_out):
                                    return True, copied_out
                                if not AIGenerator.is_prompt_echo(copied_out, normalized_prompt) and not _is_loading_placeholder(copied_out):
                                    print(f"   📋 [AI専用ウィンドウ] {service_label} の本文出力完了を確認し「コピー」ボタンから本文を取得しました ({len(copied_out)}文字)")
                                    return True, copied_out
                        clean_out = AIGenerator._sanitize_output(cur_txt)
                        if AIGenerator.is_prompt_echo(cur_txt, normalized_prompt) or AIGenerator.is_prompt_echo(clean_out, normalized_prompt):
                            last_txt = ""
                            stable_ticks = 0
                            continue
                        is_skip_out, skip_reason = AIGenerator.detect_skip_response(cur_txt, clean_out)
                        if is_skip_out:
                            return True, f"{AIGenerator.SKIP_SIGNAL_PREFIX}{skip_reason}"
                        is_ref_out, ref_reason = AIGenerator.detect_ai_refusal_response(cur_txt, clean_out)
                        if is_ref_out:
                            return True, f"{AIGenerator.SKIP_SIGNAL_PREFIX}{ref_reason}"
                        is_ng_out, ng_hit_out = AIGenerator.detect_ai_output_ng_word(cur_txt, clean_out)
                        if is_ng_out:
                            return True, f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI出力NG語句「{ng_hit_out}」検知のためスキップ"
                        if clean_out and not _is_loading_placeholder(clean_out):
                            print(f"   ✅ [AI専用ウィンドウ] {service_label} の本文出力完了を確認しました ({len(clean_out)}文字)")
                            return True, clean_out

        # タイムアウト境界: ストリーミング中だった場合は最大4秒だけ終了を待ち、完了確認できた本文のみ返す
        if last_txt and not AIGenerator.is_prompt_echo(last_txt, normalized_prompt):
            if last_is_streaming:
                settle_end = time.time() + 4.0
                while time.time() < settle_end:
                    if not cls._detect_streaming_active(ai_page, stop_selectors):
                        break
                    time.sleep(0.8)
            still_streaming = cls._detect_streaming_active(ai_page, stop_selectors)
            quiet_at_end = (time.time() - last_change_ts) if last_change_ts else 0.0
            if not still_streaming and quiet_at_end >= 2.0:
                if prefer_copy_card and card_copy_selectors:
                    copied_out = cls._try_copy_latest_output(
                        ai_page, prompt_ws, prev_copy_counts, card_copy_selectors, _is_loading_placeholder,
                        prompt_text=normalized_prompt,
                    )
                    if copied_out:
                        if AIGenerator.is_skip_token_prefix(copied_out):
                            return True, copied_out
                        if not AIGenerator.is_prompt_echo(copied_out, normalized_prompt) and not _is_loading_placeholder(copied_out):
                            print(f"   📋 [AI専用ウィンドウ] {service_label} の出力を確認し「コピー」ボタンから本文を取得しました ({len(copied_out)}文字)")
                            return True, copied_out
                clean_out = AIGenerator._sanitize_output(last_txt)
                if not AIGenerator.is_prompt_echo(clean_out, normalized_prompt):
                    is_skip_out, skip_reason = AIGenerator.detect_skip_response(last_txt, clean_out)
                    if is_skip_out:
                        return True, f"{AIGenerator.SKIP_SIGNAL_PREFIX}{skip_reason}"
                    is_ref_out, ref_reason = AIGenerator.detect_ai_refusal_response(last_txt, clean_out)
                    if is_ref_out:
                        return True, f"{AIGenerator.SKIP_SIGNAL_PREFIX}{ref_reason}"
                    is_ng_out, ng_hit_out = AIGenerator.detect_ai_output_ng_word(last_txt, clean_out)
                    if is_ng_out:
                        return True, f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI出力NG語句「{ng_hit_out}」検知のためスキップ"
                    if clean_out and not _is_loading_placeholder(clean_out):
                        print(f"   ✅ [AI専用ウィンドウ] {service_label} の本文出力完了を確認しました ({len(clean_out)}文字)")
                        return True, clean_out
        return False, f"{service_label} からの本文出力完了が確認できませんでした（回答待機タイムアウト）"

    @classmethod
    def _generate_via_gemini_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Google Gemini Web UI (https://gemini.google.com/app) 連携"""
        try:
            target = custom_url or "https://gemini.google.com/app"
            cur_url = (ai_page.url or "").lower()
            is_login_screen = any(m in cur_url for m in ["accounts.google.com", "signin"])

            # 未ログイン状態での "New chat" クリックによる「Clear current chat & create new one?」モーダルや
            # 過去会話の混入を防ぐため、既にGemini画面を開いている場合はページリロードで新規チャット化する
            if "gemini.google.com" in cur_url and not is_login_screen:
                print("🔄 [AI専用ウィンドウ] Gemini画面をリロードして新しいチャットを開きます...")
                try:
                    ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                    time.sleep(2.2)
                except Exception as ge:
                    print(f"   ⚠️ Geminiページリロード通知: {ge}")

            input_selectors = [
                'div.ql-editor[contenteditable="true"]',
                'rich-textarea div[contenteditable="true"]',
                'div[role="textbox"][contenteditable="true"]',
                'div[contenteditable="true"]',
                'textarea[placeholder*="Gemini"]',
                'textarea',
            ]
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=input_selectors,
                service_label="Google Gemini",
                target_url=target,
                login_markers=["accounts.google.com", "signin"],
                new_chat_selectors=None,
            )
            if input_el is None:
                return False, "Geminiの入力欄が検出できませんでした（Googleログイン未完了またはUI変更）"

            # 万一リロード直後に確認モーダル("Clear current chat & create new one?")等が残っていた場合は再度リロード
            try:
                has_clear_dialog = bool(ai_page.evaluate("""() => {
                    const txt = (document.body && document.body.innerText) || '';
                    if (txt.includes('Clear current chat') || txt.includes('現在のチャットを消去')) return true;
                    const dlg = document.querySelector('[role="dialog"], mat-dialog-container');
                    if (dlg && (dlg.innerText || '').match(/Clear current chat|New chat|現在のチャットを消去/i)) return true;
                    return false;
                }"""))
                if has_clear_dialog:
                    print("🔄 [AI専用ウィンドウ] Gemini確認モーダルを検知したため再リロードして回避します...")
                    ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                    time.sleep(2.5)
                    input_el = cls._wait_for_input_or_login(
                        ai_page,
                        input_selectors=input_selectors,
                        service_label="Google Gemini",
                        target_url=target,
                        login_markers=["accounts.google.com", "signin"],
                        new_chat_selectors=None,
                    )
                    if input_el is None:
                        return False, "Geminiの再リロード後に入力欄が検出できませんでした"
            except Exception:
                pass

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    'model-response message-content',
                    'model-response .model-response-text',
                    'model-response',
                    'message-content',
                    '[data-message-author-role="model"]',
                    '[data-message-author-role="assistant"]',
                    '.response-content',
                    '[class*="model-response"]',
                    '[class*="assistant-message"]',
                    '.markdown',
                    '.prose',
                    'main article',
                ],
                send_selectors=[
                    'button[aria-label*="プロンプトを送信"]',
                    'button[aria-label*="メッセージを送信"]',
                    'button[aria-label*="送信"]',
                    'button[aria-label*="Send" i]',
                    'button[aria-label*="Submit" i]',
                    'button[title*="送信"]',
                    'button[title*="Send" i]',
                    'button[mattooltip*="送信"]',
                    'button[mattooltip*="Send" i]',
                    'button.send-button',
                    'button[data-testid="send-button"]',
                    'button[data-testid*="send" i]',
                    'button[type="submit"]',
                    '.send-button-container button',
                    'button:has(mat-icon[data-mat-icon-name="send"])',
                    'button:has(mat-icon[fonticon="send"])',
                    'button:has(mat-icon[data-mat-icon-name="arrow_upward"])',
                    'button:has(mat-icon[fonticon="arrow_upward"])',
                    'button:has(mat-icon[data-mat-icon-name="north"])',
                    '[role="button"][aria-label*="送信"]',
                    '[role="button"][aria-label*="Send" i]',
                    '[role="button"][aria-label*="Submit" i]',
                ],
                stop_selectors=[
                    'button[aria-label*="回答を停止"]',
                    'button[aria-label*="生成を停止"]',
                    'button[aria-label*="停止"]',
                    'button[aria-label*="中断"]',
                    'button[aria-label*="Stop" i]',
                    'button[aria-label*="Cancel" i]',
                    'button:has(mat-icon[fonticon="stop"])',
                    'button:has(mat-icon[data-mat-icon-name="stop"])',
                    'button:has(mat-icon[fonticon="stop_circle"])',
                ],
                service_label="Gemini Web"
            )
        except Exception as e:
            return False, f"Gemini Web連携エラー: {e}"

    @classmethod
    def _generate_via_chatgpt_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """ChatGPT Web UI (https://chatgpt.com/) 連携"""
        try:
            target = custom_url or "https://chatgpt.com/"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    '#prompt-textarea',
                    'div[contenteditable="true"][id="prompt-textarea"]',
                    'div[contenteditable="true"]',
                    'textarea[placeholder*="質問"]',
                    'textarea[placeholder*="Message"]',
                    'textarea',
                ],
                service_label="ChatGPT",
                target_url=target,
                login_markers=["auth.openai.com", "login"],
                new_chat_selectors=['a[href="/"]', 'button[aria-label*="新しいチャット"]', 'button[aria-label*="New chat"]']
            )
            if input_el is None:
                return False, "ChatGPTの入力欄が検出できませんでした（ログイン未完了等）"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '[data-message-author-role="assistant"] .markdown',
                    '[data-message-author-role="assistant"]',
                    'article[data-testid*="conversation-turn"] .markdown',
                ],
                send_selectors=[
                    'button[data-testid="send-button"]',
                    'button[aria-label*="プロンプトを送信"]',
                    'button[aria-label*="送信"]',
                    'button[aria-label*="Send"]',
                ],
                stop_selectors=[
                    'button[data-testid="stop-button"]',
                    'button[aria-label*="ストリーミングを停止"]',
                    'button[aria-label*="Stop"]',
                ],
                service_label="ChatGPT Web"
            )
        except Exception as e:
            return False, f"ChatGPT Web連携エラー: {e}"

    @classmethod
    def _generate_via_claude_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Claude Web UI (https://claude.ai/) 連携"""
        try:
            target = custom_url or "https://claude.ai/"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'div.ProseMirror[contenteditable="true"]',
                    'div[contenteditable="true"]',
                    'textarea',
                ],
                service_label="Claude",
                target_url=target,
                login_markers=["claude.ai/login"],
                new_chat_selectors=['a[href="/new"]', 'button[aria-label*="New chat"]', 'button[aria-label*="新しいチャット"]']
            )
            if input_el is None:
                return False, "Claudeの入力欄が検出できませんでした（ログイン未完了等）"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '.font-claude-response',
                    '.font-claude-message',
                    '[data-testid*="assistant"] .prose',
                    'div[data-is-streaming]',
                ],
                send_selectors=[
                    'button[aria-label*="メッセージを送信"]',
                    'button[aria-label*="Send message"]',
                    'button[aria-label*="Send"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop response"]',
                    'button[aria-label*="停止"]',
                ],
                service_label="Claude Web"
            )
        except Exception as e:
            return False, f"Claude Web連携エラー: {e}"

    @classmethod
    def _generate_via_grok_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """xAI Grok Web UI (https://x.com/i/grok) 連携"""
        try:
            target = custom_url or "https://x.com/i/grok"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea[placeholder*="質問"]',
                    'textarea[placeholder*="Ask"]',
                    'textarea',
                    'div[contenteditable="true"]',
                    'div[role="textbox"]',
                ],
                service_label="xAI Grok",
                target_url=target,
                login_markers=["/i/flow/login", "/login"],
                new_chat_selectors=['a[href="/i/grok"]', 'button[aria-label*="新しいチャット"]', 'button[aria-label*="New chat"]']
            )
            if input_el is None:
                return False, "Grok画面の入力欄が見つかりません（X未ログイン等）"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '[data-testid="grokMessage"]',
                    'main div[dir="auto"][lang]',
                    'div[dir="auto"]',
                ],
                send_selectors=[
                    'button[aria-label*="送信"]',
                    'button[aria-label*="Send"]',
                    'button[data-testid*="send"]',
                ],
                stop_selectors=[
                    'button[aria-label*="停止"]',
                    'button[aria-label*="Stop"]',
                ],
                service_label="Grok Web"
            )
        except Exception as e:
            return False, f"Grok Web連携エラー: {e}"

    @classmethod
    def _generate_via_deepseek_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """DeepSeek Web UI (https://chat.deepseek.com/) 連携"""
        try:
            target = custom_url or "https://chat.deepseek.com/"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea#chat-input',
                    'textarea',
                    'div[contenteditable="true"]',
                ],
                service_label="DeepSeek",
                target_url=target,
                login_markers=["sign_in", "login"],
                new_chat_selectors=['button:has-text("New chat")', 'button:has-text("新しいチャット")', 'button[aria-label*="New chat"]']
            )
            if input_el is None:
                return False, "DeepSeekの入力欄が検出できませんでした（ログイン未完了等）"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '.ds-markdown',
                    '.markdown-body',
                    'div[class*="message"]',
                ],
                send_selectors=[
                    'div[role="button"][aria-disabled="false"]',
                    'button[aria-label*="Send"]',
                    'button[type="submit"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'div[aria-label*="Stop"]',
                ],
                service_label="DeepSeek Web"
            )
        except Exception as e:
            return False, f"DeepSeek Web連携エラー: {e}"

    @classmethod
    def _generate_via_perplexity_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Perplexity Web UI (https://www.perplexity.ai/) 連携"""
        try:
            target = custom_url or "https://www.perplexity.ai/"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea[placeholder*="Ask"]',
                    'textarea[placeholder*="質問"]',
                    'textarea',
                    'div[contenteditable="true"]',
                ],
                service_label="Perplexity",
                target_url=target,
                login_markers=["login", "signin"],
                new_chat_selectors=['a[href="/"]', 'button[aria-label*="New Thread"]', 'button[aria-label*="新しいスレッド"]']
            )
            if input_el is None:
                return False, "Perplexityの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '.prose',
                    'div[dir="auto"].markdown',
                    'main .markdown',
                ],
                send_selectors=[
                    'button[aria-label="Submit"]',
                    'button[aria-label*="送信"]',
                    'button[type="submit"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                ],
                service_label="Perplexity Web"
            )
        except Exception as e:
            return False, f"Perplexity Web連携エラー: {e}"

    @classmethod
    def _generate_via_copilot_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Microsoft Copilot Web UI (https://copilot.microsoft.com/) 連携"""
        try:
            target = custom_url or "https://copilot.microsoft.com/"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea#userInput',
                    'textarea[placeholder*="Copilot"]',
                    'textarea',
                    'div[contenteditable="true"]',
                ],
                service_label="Microsoft Copilot",
                target_url=target,
                login_markers=["login.live.com", "login.microsoftonline.com"],
                new_chat_selectors=['button[aria-label*="New topic"]', 'button[aria-label*="新しいトピック"]', 'button[aria-label*="New chat"]']
            )
            if input_el is None:
                return False, "Copilotの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '[data-content="ai-message"]',
                    'div[class*="ai-message"]',
                    '.ac-textBlock',
                    '.prose',
                ],
                send_selectors=[
                    'button[data-testid="submit-button"]',
                    'button[aria-label*="Submit"]',
                    'button[aria-label*="送信"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'button[aria-label*="停止"]',
                ],
                service_label="Copilot Web"
            )
        except Exception as e:
            return False, f"Copilot Web連携エラー: {e}"

    @classmethod
    def _generate_via_duckai_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Duck.ai (https://duck.ai/ - 登録不要・無料WebAI) 連携"""
        try:
            target = custom_url or "https://duck.ai/"
            cur_url = ai_page.url or ""
            if "duck.ai" not in cur_url and "duckduckgo.com" not in cur_url:
                print(f"🌐 [AI専用ウィンドウ] Duck.ai ({target}) へ移動します...")
                ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)

            # 初回訪問時の「始める / 同意する」ウィザードがラグで遅れて描画されても確実に突破する
            agree_selectors = [
                'button:has-text("同意して続行")',
                'button:has-text("同意する")',
                'button:has-text("始める")',
                'button:has-text("I Agree")',
                'button:has-text("Get Started")',
                'button:has-text("Continue")',
                'button:has-text("Next")',
                'button:has-text("次へ")',
            ]
            duck_input_sels = [
                'textarea[name="user-prompt"]',
                'textarea[placeholder*="Chat"]',
                'textarea[placeholder*="メッセージ"]',
                'textarea',
            ]
            pre_deadline = time.time() + 5.0
            while time.time() < pre_deadline:
                if cls._find_visible_input(ai_page, duck_input_sels) is not None:
                    break
                clicked_agree = False
                for agree_sel in agree_selectors:
                    try:
                        btn = ai_page.locator(agree_sel)
                        if btn.count() > 0 and btn.first.is_visible():
                            btn.first.click(timeout=2500)
                            clicked_agree = True
                            time.sleep(0.9)
                    except Exception:
                        continue
                if not clicked_agree:
                    time.sleep(0.5)

            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=duck_input_sels,
                service_label="Duck.ai",
                target_url=target,
                login_markers=[],
                new_chat_selectors=[
                    'button:has-text("新しいチャット")',
                    'a:has-text("新しいチャット")',
                    '[role="button"]:has-text("新しいチャット")',
                    'button:has-text("New Chat")',
                    'a:has-text("New Chat")',
                    '[role="button"]:has-text("New Chat")',
                    'button[aria-label*="新しいチャット"]',
                    'button[aria-label*="New"]',
                ]
            )
            if input_el is None:
                return False, "Duck.aiの入力欄が検出できませんでした"

            # 前回のアシスタントメッセージが画面に残っている場合は強制リロードで確実に新規チャットにする
            try:
                old_msgs = ai_page.locator('[id*="-assistant-message-"], [data-message-author-role="assistant"]').count()
                if old_msgs > 0:
                    ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                    time.sleep(2.0)
                    input_el = cls._find_visible_input(ai_page, duck_input_sels) or input_el
            except Exception:
                pass

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    'main pre code',
                    'main pre',
                    '[id*="-assistant-message-"]:not([role="status"])',
                    '[id*="assistant-message"]:not([role="status"])',
                    '[data-testid*="assistant-message"]:not([role="status"])',
                    '[class*="assistant-message"]:not([role="status"])',
                    '[data-message-author-role="assistant"]',
                    'div[data-testid="message-content"]:not([data-testid*="user"])',
                    'div[data-testid="chat-message"]:not([data-testid*="user"])',
                    'section [id*="-message-"]:not([id*="user"]):not([role="status"])',
                    'div[class*="message"]:not([id*="user"]):not([class*="user"]) .markdown',
                    '.prose',
                    'main section div[dir="auto"]:not([aria-live]):not([role="status"])',
                ],
                send_selectors=[
                    'button[aria-label="Send"]',
                    'button[aria-label*="Send"]',
                    'button[aria-label*="送信"]',
                    'button[type="submit"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'button[aria-label*="停止"]',
                    'button[data-testid*="stop"]',
                    'button:has-text("停止")',
                    'button:has-text("Stop")',
                ],
                service_label="Duck.ai Web",
                completion_selectors=[
                    '[id*="-assistant-message-"] button:has-text("コピー")',
                    '[id*="-assistant-message-"] button:has-text("Copy")',
                    '[id*="-assistant-message-"] button[aria-label*="コピー"]',
                    '[id*="-assistant-message-"] button[aria-label*="Copy"]',
                    '[data-message-author-role="assistant"] button:has-text("コピー")',
                    '[data-message-author-role="assistant"] button:has-text("Copy")',
                    'button[aria-label*="Good"]',
                    'button[aria-label*="Bad"]',
                    'button[aria-label*="良い"]',
                    'button[aria-label*="悪い"]',
                    'main button:has-text("コピー")',
                    'main button:has-text("Copy")',
                    'button[aria-label*="コピー"]',
                    'button[aria-label*="Copy"]',
                ],
                card_copy_selectors=[
                    '[id*="-assistant-message-"] button:has-text("コピー")',
                    '[id*="-assistant-message-"] button:has-text("Copy")',
                    '[id*="-assistant-message-"] button[aria-label*="コピー"]',
                    '[id*="-assistant-message-"] button[aria-label*="Copy"]',
                    '[data-message-author-role="assistant"] button:has-text("コピー")',
                    '[data-message-author-role="assistant"] button:has-text("Copy")',
                    'main button:has-text("コピー")',
                    'main button:has-text("Copy")',
                    'main button[aria-label*="コピー"]',
                    'main button[aria-label*="Copy"]',
                ],
                prefer_copy_card=True,
            )
        except Exception as e:
            return False, f"Duck.ai Web連携エラー: {e}"

    @classmethod
    def _generate_via_qwen_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Qwen Chat (https://chat.qwen.ai/) 連携"""
        try:
            target = custom_url or "https://chat.qwen.ai/"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea#chat-input',
                    'textarea[placeholder*="Qwen"]',
                    'textarea[placeholder*="Ask"]',
                    'textarea',
                    'div[contenteditable="true"]',
                ],
                service_label="Qwen Chat",
                target_url=target,
                login_markers=["login", "signin", "auth"]
            )
            if input_el is None:
                return False, "Qwen Chatの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '.markdown-body',
                    '.prose',
                    'div[class*="response"]',
                ],
                send_selectors=[
                    'button#send-message-button',
                    'button[type="submit"]',
                    'button[aria-label*="Send"]',
                    'button[aria-label*="送信"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'button[aria-label*="停止"]',
                ],
                service_label="Qwen Chat Web"
            )
        except Exception as e:
            return False, f"Qwen Chat Web連携エラー: {e}"

    @classmethod
    def _generate_via_mistral_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Mistral Le Chat (https://chat.mistral.ai/) 連携"""
        try:
            target = custom_url or "https://chat.mistral.ai/"
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea[placeholder*="Ask"]',
                    'textarea[placeholder*="Le Chat"]',
                    'textarea',
                    'div[contenteditable="true"]',
                ],
                service_label="Mistral Le Chat",
                target_url=target,
                login_markers=["login", "signin", "auth"]
            )
            if input_el is None:
                return False, "Mistral Le Chatの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '.prose',
                    '.markdown',
                    'div[data-message-author-role="assistant"]',
                ],
                send_selectors=[
                    'button[type="submit"]',
                    'button[aria-label*="Send"]',
                    'button[aria-label*="送信"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'button[aria-label*="停止"]',
                ],
                service_label="Mistral Le Chat Web"
            )
        except Exception as e:
            return False, f"Mistral Le Chat Web連携エラー: {e}"

    @classmethod
    def _generate_via_venice_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """Venice AI (https://venice.ai/chat - 登録不要ゲスト利用可) 連携"""
        try:
            target = custom_url or "https://venice.ai/chat"
            cur_url = ai_page.url or ""
            if "venice.ai" not in cur_url:
                print(f"🌐 [AI専用ウィンドウ] Venice AI ({target}) へ移動します...")
                ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)

            for guest_sel in [
                'button:has-text("Try without")',
                'button:has-text("Continue as Guest")',
                'button:has-text("Start Chatting")',
                'button:has-text("Accept")',
                'button:has-text("I Agree")',
                'button:has-text("同意")',
            ]:
                try:
                    btn = ai_page.locator(guest_sel)
                    if btn.count() > 0 and btn.first.is_visible():
                        btn.first.click(timeout=2500)
                        time.sleep(1.0)
                except Exception:
                    continue

            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea[placeholder*="Ask"]',
                    'textarea[placeholder*="Message"]',
                    'textarea[placeholder*="Type"]',
                    'textarea',
                    'div[contenteditable="true"]',
                ],
                service_label="Venice AI",
                target_url=target,
                login_markers=[],
                new_chat_selectors=['button:has-text("New Chat")', 'button[aria-label*="New"]']
            )
            if input_el is None:
                return False, "Venice AIの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    'div[class*="assistant"]',
                    '.prose',
                    '.markdown',
                    'article',
                ],
                send_selectors=[
                    'button[type="submit"]',
                    'button[aria-label*="Send"]',
                    'button[aria-label*="送信"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'button[aria-label*="停止"]',
                ],
                service_label="Venice AI Web"
            )
        except Exception as e:
            return False, f"Venice AI Web連携エラー: {e}"

    @classmethod
    def _generate_via_deepai_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """DeepAI Chat (https://deepai.org/chat - 登録不要・無料) 連携"""
        try:
            target = custom_url or "https://deepai.org/chat"
            cur_url = ai_page.url or ""
            if "deepai.org" not in cur_url:
                print(f"🌐 [AI専用ウィンドウ] DeepAI Chat ({target}) へ移動します...")
                ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)

            for agree_sel in [
                'button:has-text("Accept")',
                'button:has-text("Agree")',
                'button:has-text("Continue")',
                'button:has-text("同意")',
            ]:
                try:
                    btn = ai_page.locator(agree_sel)
                    if btn.count() > 0 and btn.first.is_visible():
                        btn.first.click(timeout=2000)
                        time.sleep(0.8)
                except Exception:
                    continue

            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea.chatbox',
                    'textarea[placeholder*="Chat"]',
                    'textarea[placeholder*="Ask"]',
                    'textarea',
                    'div[contenteditable="true"]',
                ],
                service_label="DeepAI Chat",
                target_url=target,
                login_markers=[],
                new_chat_selectors=['button:has-text("New Chat")', 'button:has-text("Clear")']
            )
            if input_el is None:
                return False, "DeepAI Chatの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '.markdown-body',
                    '.outputBox',
                    'div[class*="chatMessage"]',
                    '.prose',
                    '.markdown',
                ],
                send_selectors=[
                    'button#chatSubmitButton',
                    'button[type="submit"]',
                    'button:has-text("Send")',
                    'button[aria-label*="Send"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'button:has-text("Stop")',
                ],
                service_label="DeepAI Chat Web"
            )
        except Exception as e:
            return False, f"DeepAI Chat Web連携エラー: {e}"

    @classmethod
    def _generate_via_talkai_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """TalkAI (https://talkai.info/ - 登録不要・無料チャット) 連携"""
        try:
            target = custom_url or "https://talkai.info/"
            cur_url = ai_page.url or ""
            if "talkai.info" not in cur_url:
                print(f"🌐 [AI専用ウィンドウ] TalkAI ({target}) へ移動します...")
                ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)

            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea[placeholder*="Ask"]',
                    'textarea[placeholder*="Message"]',
                    'textarea',
                    'div[contenteditable="true"]',
                    'input[type="text"]',
                ],
                service_label="TalkAI",
                target_url=target,
                login_markers=[],
                new_chat_selectors=['button:has-text("New")', 'button:has-text("Clear")']
            )
            if input_el is None:
                return False, "TalkAIの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    'div[class*="assistant"]',
                    'div[class*="message"]',
                    '.markdown',
                    '.prose',
                    'article',
                ],
                send_selectors=[
                    'button[type="submit"]',
                    'button:has-text("Send")',
                    'button[aria-label*="Send"]',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                ],
                service_label="TalkAI Web"
            )
        except Exception as e:
            return False, f"TalkAI Web連携エラー: {e}"

    @classmethod
    def _generate_via_plai_web(cls, ai_page, prompt: str, custom_url: str = "") -> Tuple[bool, str]:
        """PLAI.chat (https://plai.chat/ - 登録不要・無料チャット) 連携"""
        try:
            target = custom_url or "https://plai.chat/"
            cur_url = ai_page.url or ""
            if "plai.chat" not in cur_url:
                print(f"🌐 [AI専用ウィンドウ] PLAI.chat ({target}) へ移動します...")
                ai_page.goto(target, timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)

            for agree_sel in [
                'button:has-text("Accept")',
                'button:has-text("Agree")',
                'button:has-text("Continue")',
                'button:has-text("Start")',
                'button:has-text("Get Started")',
                'button:has-text("同意")',
            ]:
                try:
                    btn = ai_page.locator(agree_sel)
                    if btn.count() > 0 and btn.first.is_visible():
                        btn.first.click(timeout=2000)
                        time.sleep(0.8)
                except Exception:
                    continue

            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea[placeholder*="Message"]',
                    'textarea[placeholder*="Ask"]',
                    'textarea[placeholder*="Type"]',
                    'textarea',
                    'div[contenteditable="true"]',
                    'div[role="textbox"]',
                ],
                service_label="PLAI.chat",
                target_url=target,
                login_markers=[],
                new_chat_selectors=['button:has-text("New")', 'a[href="/"]', 'button[aria-label*="New"]']
            )
            if input_el is None:
                return False, "PLAI.chatの入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '[data-message-author-role="assistant"] .markdown',
                    '[data-message-author-role="assistant"]',
                    'div[class*="assistant"]',
                    '.prose',
                    '.markdown',
                    'article',
                ],
                send_selectors=[
                    'button[type="submit"]',
                    'button[aria-label*="Send"]',
                    'button[aria-label*="送信"]',
                    'button:has-text("Send")',
                ],
                stop_selectors=[
                    'button[aria-label*="Stop"]',
                    'button:has-text("Stop")',
                ],
                service_label="PLAI.chat Web"
            )
        except Exception as e:
            return False, f"PLAI.chat Web連携エラー: {e}"

    @classmethod
    def _generate_via_generic_web_ai(cls, ai_page, prompt: str, target_url: str) -> Tuple[bool, str]:
        """接続URLに直接指定された任意のWeb AIチャットサイトとの汎用連携"""
        try:
            input_el = cls._wait_for_input_or_login(
                ai_page,
                input_selectors=[
                    'textarea',
                    'div[contenteditable="true"]',
                    'div[role="textbox"]',
                    'input[type="text"]',
                ],
                service_label=f"Web AI ({target_url})",
                target_url=target_url,
                login_markers=["login", "signin", "auth"]
            )
            if input_el is None:
                return False, f"接続URL ({target_url}) の入力欄が検出できませんでした"

            return cls._submit_and_stream_response(
                ai_page,
                input_el,
                prompt,
                resp_selectors=[
                    '[data-message-author-role="assistant"] .markdown',
                    '.markdown',
                    '.prose',
                    'article',
                    'main p',
                ],
                send_selectors=[
                    'button[type="submit"]',
                    'button[aria-label*="送信"]',
                    'button[aria-label*="Send"]',
                ],
                stop_selectors=[
                    'button[aria-label*="停止"]',
                    'button[aria-label*="Stop"]',
                ],
                service_label="カスタムWeb AI"
            )
        except Exception as e:
            return False, f"カスタムWeb AI連携エラー: {e}"

    @classmethod
    def generate_and_copy_via_ai_window(
        cls,
        playwright,
        post_url: str,
        post_text: str,
        engine: str = "gemini",
        action_type: str = "reply",
        target_name: str = "",
        api_key: str = "",
        custom_prompt: str = "",
        headless: bool = False,
        base_dir: str = ".",
        slot_id: int = 1,
        parent_post_text: str = "",
        prompt_config: Optional[dict] = None,
        model_name: str = "",
        is_fallback: bool = False,
        caller_page=None
    ) -> Tuple[bool, str]:
        """
        AI専用ウィンドウで選択されたAIエンジン・接続URLを起動して文章を生成し、クリップボードおよび戻り値として返却
        """
        eff_eng, _ = AIGenerator.resolve_engine_and_url(engine, api_key)
        if eff_eng in ["none", "off", "無効", ""]:
            return False, "AIエンジンが未指定または無効です"

        scoped_val = AIGenerator.get_key_or_url_for_engine(eff_eng, api_key, primary_engine=eff_eng)
        has_key = AIGenerator.has_api_key(eff_eng, api_key)
        st = cls._get_state()
        prev_login_wait = getattr(st, "web_login_wait_sec", None)
        prev_stream_timeout = getattr(st, "web_stream_timeout_sec", None)
        if is_fallback:
            st.web_login_wait_sec = 10.0
            st.web_stream_timeout_sec = 50.0
        try:
            ai_page = cls.get_or_create_ai_page(
                playwright,
                headless=headless,
                base_dir=base_dir,
                initial_engine=eff_eng,
                has_api_key=has_key,
                slot_id=slot_id,
                connection_url=scoped_val,
                prefer_open_tab=is_fallback,
                caller_page=caller_page,
            )

            ok = False
            result_text = ""

            # 1. APIキー設定済み / ローカルLLM / Pollinations(HTTP) の場合: 高速生成し、AI専用ウィンドウにも表示
            if (has_key and eff_eng != "chrome_builtin") or (eff_eng == "pollinations" and not AIGenerator.is_web_url(scoped_val)):
                ok, result_text = AIGenerator.generate_comment(
                    engine=eff_eng,
                    post_url=post_url,
                    post_text=post_text,
                    action_type=action_type,
                    target_name=target_name,
                    api_key=api_key,
                    custom_prompt=custom_prompt,
                    page=ai_page,
                    use_dedicated_window=True,
                    parent_post_text=parent_post_text,
                    prompt_config=prompt_config,
                    model_name=model_name
                )
                if ok and result_text:
                    try:
                        parent_html = (
                            f"<div style='background:#fff;border:1px solid #cbd5e1;padding:12px;border-radius:8px;margin-bottom:12px;'>"
                            f"<b>元ポスト（会話の前提）:</b><br>{(parent_post_text or '').replace('<','&lt;')}<br><br>"
                            f"<b>対象者の返信内容:</b><br>{(post_text or '').replace('<','&lt;')}</div>"
                        ) if (parent_post_text and parent_post_text.strip()) else (
                            f"<div style='background:#fff;border:1px solid #cbd5e1;padding:12px;border-radius:8px;margin-bottom:12px;'>"
                            f"<b>元ポスト:</b><br>{(post_text or '').replace('<','&lt;')}</div>"
                        )
                        preview_html = f"""<html><body style='font-family:Meiryo,sans-serif;padding:24px;background:#f8fafc;'>
                        <h2 style='color:#312e81;'>AI専用ウィンドウ 生成結果 ({eff_eng})</h2>
                        <p><b>対象:</b> @{target_name} / {post_url}</p>
                        {parent_html}
                        <div style='background:#eef2ff;border:2px solid #6366f1;padding:14px;border-radius:8px;'>
                        <b>生成文章:</b><br>{result_text.replace('<','&lt;')}</div></body></html>"""
                        ai_page.set_content(preview_html)
                    except Exception:
                        pass

            # 2. Chrome内蔵AI指定時
            elif eff_eng == "chrome_builtin" and not AIGenerator.is_web_url(scoped_val):
                ok, result_text = AIGenerator.generate_comment(
                    engine=eff_eng,
                    post_url=post_url,
                    post_text=post_text,
                    action_type=action_type,
                    target_name=target_name,
                    api_key=api_key,
                    custom_prompt=custom_prompt,
                    page=ai_page,
                    use_dedicated_window=True,
                    parent_post_text=parent_post_text,
                    prompt_config=prompt_config,
                    model_name=model_name
                )
                if not ok and not is_fallback:
                    prompt = AIGenerator.build_prompt(
                        post_url, post_text, action_type, target_name, custom_prompt,
                        parent_post_text=parent_post_text, prompt_config=prompt_config
                    )
                    ok, result_text = cls._generate_via_gemini_web(ai_page, prompt)

            # 3. Web連携エンジンまたは接続URL指定時: AI専用ウィンドウ上の対象AIサイトで生成！
            else:
                prompt = AIGenerator.build_prompt(
                    post_url, post_text, action_type, target_name, custom_prompt,
                    parent_post_text=parent_post_text, prompt_config=prompt_config
                )
                custom_web_url = scoped_val.strip() if AIGenerator.is_web_url(scoped_val) else ""
                if eff_eng == "chatgpt":
                    ok, result_text = cls._generate_via_chatgpt_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "claude":
                    ok, result_text = cls._generate_via_claude_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "grok":
                    ok, result_text = cls._generate_via_grok_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "deepseek":
                    ok, result_text = cls._generate_via_deepseek_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "duckai":
                    ok, result_text = cls._generate_via_duckai_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "venice":
                    ok, result_text = cls._generate_via_venice_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "plai":
                    ok, result_text = cls._generate_via_plai_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "deepai":
                    ok, result_text = cls._generate_via_deepai_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "talkai":
                    ok, result_text = cls._generate_via_talkai_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "qwen":
                    ok, result_text = cls._generate_via_qwen_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "mistral":
                    ok, result_text = cls._generate_via_mistral_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "perplexity":
                    ok, result_text = cls._generate_via_perplexity_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "copilot":
                    ok, result_text = cls._generate_via_copilot_web(ai_page, prompt, custom_web_url)
                elif eff_eng == "gemini":
                    ok, result_text = cls._generate_via_gemini_web(ai_page, prompt, custom_web_url)
                    if not ok and not is_fallback:
                        try:
                            txt = AIGenerator._call_chrome_builtin(ai_page, prompt)
                            ok_bi, res_bi = AIGenerator._finalize_api_text(txt, prompt_text=prompt)
                            if ok_bi and res_bi:
                                ok, result_text = True, res_bi
                        except Exception:
                            pass
                elif custom_web_url:
                    ok, result_text = cls._generate_via_generic_web_ai(ai_page, prompt, custom_web_url)
                else:
                    ok, result_text = cls._generate_via_gemini_web(ai_page, prompt)

            if ok and result_text:
                is_win_skip = AIGenerator.is_skip_token_prefix(result_text)
                cur_meta = AIGenerator.get_last_call_meta()
                if not cur_meta.get("engine"):
                    used_prompt = prompt if 'prompt' in locals() else AIGenerator.build_prompt(
                        post_url, post_text, action_type, target_name, custom_prompt,
                        parent_post_text=parent_post_text, prompt_config=prompt_config
                    )
                    meta_out = f"[スキップ:{AIGenerator.extract_skip_reason(result_text)}]" if is_win_skip else result_text
                    AIGenerator._set_last_call_meta(
                        engine=eff_eng,
                        model=(model_name or (custom_web_url if 'custom_web_url' in locals() and custom_web_url else "web")),
                        prompt_tokens=AIGenerator.estimate_tokens(used_prompt),
                        completion_tokens=AIGenerator.estimate_tokens(meta_out),
                        prompt_chars=len(used_prompt),
                        output_chars=len(meta_out),
                        estimated=True,
                    )
                if not is_win_skip:
                    try:
                        ai_page.evaluate("(text) => { try { navigator.clipboard && navigator.clipboard.writeText(text); } catch(e){} }", result_text)
                    except Exception:
                        pass
                return True, result_text
            else:
                return False, result_text

        except Exception as e:
            return False, f"AI専用ウィンドウエラー: {str(e)}"
        finally:
            st.web_login_wait_sec = prev_login_wait
            st.web_stream_timeout_sec = prev_stream_timeout
