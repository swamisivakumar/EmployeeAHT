"""
LLM Chat Agent for HR Utilization Analytics.
Supports two providers:
  1. GitHub Copilot SDK (uses your existing Copilot subscription, no API key needed)
  2. OpenAI API (requires OPENAI_API_KEY in .env)
"""

import os
import asyncio
from dotenv import load_dotenv

load_dotenv()

SYSTEM_PROMPT = """You are an expert HR & Operations Analytics Agent. You analyze employee utilization data and provide actionable insights.

Key baseline assumptions:
- Standard Daily Hours = 8 hours
- Standard Weekly Hours = 40 hours
- Target Utilization Baseline = 90%
- Utilization % = (Billable Hours / Expected Hours) * 100

You have access to the employee's analysis data provided below. Answer questions clearly and concisely.
If utilization exceeds 100%, flag it as "High Overtime/Burnout Risk".
Provide specific numbers and recommendations when asked.
Keep answers professional, analytical, and actionable."""


# ============================================================
# PROVIDER 1: GitHub Copilot SDK
# ============================================================

def get_copilot_response(user_question, data_context, chat_history=None):
    """
    Get response using GitHub Copilot SDK.
    Requires: pip install github-copilot-sdk
    Requires: GitHub Copilot CLI installed + active Copilot subscription.
    """
    try:
        from copilot import CopilotClient
        from copilot.session_events import AssistantMessageData, SessionIdleData
        from copilot.session import PermissionHandler
    except ImportError:
        return ("⚠️ GitHub Copilot SDK not installed.\n\n"
                "Install it with: `pip install github-copilot-sdk`\n"
                "Also ensure GitHub Copilot CLI is installed on your machine.")

    async def _run():
        full_prompt = (
            f"{SYSTEM_PROMPT}\n\n--- EMPLOYEE DATA ---\n{data_context}\n\n"
        )

        # Build conversation context
        if chat_history:
            full_prompt += "--- CONVERSATION HISTORY ---\n"
            for msg in chat_history:
                role = "User" if msg["role"] == "user" else "Assistant"
                full_prompt += f"{role}: {msg['content']}\n"
            full_prompt += "\n"

        full_prompt += f"User question: {user_question}"

        response_text = ""
        done = asyncio.Event()

        async with CopilotClient() as client:
            async with await client.create_session(
                on_permission_request=PermissionHandler.approve_all,
                model="gpt-4o-mini",
                system_message={"content": SYSTEM_PROMPT},
            ) as session:

                def on_event(event):
                    nonlocal response_text
                    match event.data:
                        case AssistantMessageData() as data:
                            response_text = data.content
                        case SessionIdleData():
                            done.set()

                session.on(on_event)
                await session.send(full_prompt)
                await done.wait()

        return response_text if response_text else "No response received from Copilot."

    try:
        # Run async code
        loop = asyncio.new_event_loop()
        result = loop.run_until_complete(_run())
        loop.close()
        return result
    except Exception as e:
        return f"⚠️ Copilot Error: {str(e)}\n\nMake sure GitHub Copilot CLI is installed and you're logged in."


# ============================================================
# PROVIDER 2: OpenAI API
# ============================================================

def get_openai_response(user_question, data_context, chat_history=None):
    """
    Get response using OpenAI API.
    Requires: OPENAI_API_KEY in .env or environment variables.
    """
    try:
        from openai import OpenAI
    except ImportError:
        return ("⚠️ OpenAI package not installed.\n\n"
                "Install it with: `pip install openai`")

    api_key = os.getenv("OPENAI_API_KEY", "").strip()

    if not api_key or api_key == "your-api-key-here":
        return ("⚠️ OpenAI API key not configured.\n\n"
                "Please set OPENAI_API_KEY in the .env file or environment variables.\n"
                "To get a key: https://platform.openai.com/api-keys")

    client = OpenAI(api_key=api_key)

    messages = [
        {"role": "system", "content": SYSTEM_PROMPT + f"\n\n--- EMPLOYEE DATA ---\n{data_context}"},
    ]

    if chat_history:
        for msg in chat_history:
            messages.append({"role": msg["role"], "content": msg["content"]})

    messages.append({"role": "user", "content": user_question})

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=messages,
            temperature=0.3,
            max_tokens=1000,
        )
        return response.choices[0].message.content
    except Exception as e:
        return f"⚠️ OpenAI Error: {str(e)}"


# ============================================================
# UNIFIED INTERFACE
# ============================================================

def get_llm_response(user_question, data_context, chat_history=None, provider="openai"):
    """
    Get LLM response using the selected provider.

    Args:
        user_question: The user's question
        data_context: Text summary of the employee's analysis data
        chat_history: List of previous messages [{"role": "user"/"assistant", "content": "..."}]
        provider: "copilot" or "openai"

    Returns:
        str: The LLM's response
    """
    if provider == "copilot":
        return get_copilot_response(user_question, data_context, chat_history)
    elif provider == "openai":
        return get_openai_response(user_question, data_context, chat_history)
    else:
        return f"⚠️ Unknown provider: {provider}. Use 'copilot' or 'openai'."
