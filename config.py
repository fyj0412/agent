"""
LLM 配置模块
==========================================
支持多种大语言模型后端：
  - demo:    演示模式，无需LLM，使用预置数据直接生成Excel
  - openai:  OpenAI 官方API（GPT-4o 等）
  - deepseek: DeepSeek API（国产高性价比模型）
  - ollama:  本地 Ollama 服务（完全离线免费）
  - custom:  自定义 OpenAI 兼容API（通义千问/GLM等）

配置方式：编辑项目根目录下的 .env 文件，设置 LLM_PROVIDER 及对应参数。
"""
import os
from dotenv import load_dotenv, find_dotenv

# 加载 .env 环境变量文件
load_dotenv(find_dotenv())


def get_llm():
    """
    根据环境变量配置返回对应的 LLM 实例。

    Returns:
        crewAI LLM 实例；若为演示模式（demo），返回 None。

    Raises:
        ValueError: 当必需的 API 密钥未配置时抛出。
        ImportError: 非 demo 模式下未安装 crewai 时抛出。
    """
    # 读取提供商配置，默认为演示模式
    provider = os.getenv("LLM_PROVIDER", "demo").lower().strip()

    # ========== 演示模式 ==========
    if provider == "demo":
        print("[配置] 当前为演示模式（demo），不使用LLM，将使用预置数据直接生成Excel")
        return None

    # ========== 非 demo 模式：延迟导入 crewAI ==========
    # 演示模式无需安装 crewai，只有使用真实 LLM 时才需要
    try:
        from crewai import LLM
    except ImportError:
        raise ImportError(
            "使用 LLM 模式需要安装 crewai，请运行: pip install crewai"
        )

    # ========== 本地 Ollama 模式 ==========
    if provider == "ollama":
        model = os.getenv("OLLAMA_MODEL", "qwen2.5:7b")
        base_url = os.getenv("OLLAMA_BASE_URL", "http://localhost:11434")
        print(f"[配置] 使用本地Ollama模型: {model}（{base_url}）")
        return LLM(
            model=f"ollama/{model}",
            base_url=base_url,
            temperature=0.7,
        )

    # ========== DeepSeek 模式 ==========
    elif provider == "deepseek":
        api_key = os.getenv("DEEPSEEK_API_KEY", "")
        model = os.getenv("DEEPSEEK_MODEL", "deepseek-chat")
        if not api_key:
            raise ValueError(
                "DEEPSEEK_API_KEY 未设置，请在 .env 文件中配置 "
                "（参考 .env.example）"
            )
        print(f"[配置] 使用 DeepSeek API: {model}")
        return LLM(
            model=f"deepseek/{model}",
            api_key=api_key,
            temperature=0.7,
        )

    # ========== OpenAI 模式 ==========
    elif provider == "openai":
        api_key = os.getenv("OPENAI_API_KEY", "")
        model = os.getenv("OPENAI_MODEL", "gpt-4o-mini")
        base_url = os.getenv("OPENAI_BASE_URL", "").strip() or None
        if not api_key:
            raise ValueError(
                "OPENAI_API_KEY 未设置，请在 .env 文件中配置 "
                "（参考 .env.example）"
            )
        print(f"[配置] 使用 OpenAI API: {model}")
        kwargs: dict = {
            "model": model,
            "api_key": api_key,
            "temperature": 0.7,
        }
        if base_url:
            # 支持代理或兼容API端点
            kwargs["base_url"] = base_url
        return LLM(**kwargs)

    # ========== 自定义 OpenAI 兼容模式 ==========
    elif provider == "custom":
        api_key = os.getenv("LLM_API_KEY", "")
        model = os.getenv("LLM_MODEL", "")
        base_url = os.getenv("LLM_BASE_URL", "")
        if not all([api_key, model, base_url]):
            raise ValueError(
                "自定义模式需同时设置 LLM_API_KEY、LLM_MODEL、LLM_BASE_URL "
                "（参考 .env.example）"
            )
        print(f"[配置] 使用自定义API: {model}（{base_url}）")
        return LLM(
            model=model,
            api_key=api_key,
            base_url=base_url,
            temperature=0.7,
        )

    # ========== 未知提供商 ==========
    else:
        raise ValueError(
            f"不支持的 LLM_PROVIDER: {provider}\n"
            f"可选值: demo | openai | deepseek | ollama | custom"
        )
