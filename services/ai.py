import json
import os
import re
from pydantic import BaseModel, Field


class Classification(BaseModel):
    master_id: str = Field(alias='Master ID')
    experience: str = Field(alias='Experience')
    repeat_behaviour: str = Field(alias='Repeat Behaviour')
    ninety_day_eligibility: str = Field(alias='90-Day Eligibility')
    demand_trigger: str = Field(alias='Demand Trigger')
    alternative_provider: str = Field(alias='Alternative Provider')
    barrier: str = Field(alias='Standardised Barrier')
    driver: str = Field(alias='Standardised Driver')
    unmet_need: str = Field(alias='Unmet Need')
    city: str = Field(alias='City')
    city_tier: str = Field(alias='City Tier')
    household_type: str = Field(alias='Household Type')
    acquisition_channel: str = Field(alias='Acquisition Channel')
    product_controllability: str = Field(alias='Product Controllability')
    evidence_confidence: str = Field(alias='Evidence Confidence')
    ai_reasoning: str = Field(alias='AI Reasoning')
    data_quality_flag: str = Field(alias='Data Quality Flag')

    model_config = {'populate_by_name': True}


CLASSIFICATION_PROMPT = '''You are a customer evidence classification engine. Use only the supplied evidence.
Do not infer demographics, city tier, acquisition channel, switching, or 90-day repeat behavior beyond explicit evidence.
Preserve contradictions and use Unknown when insufficient.
Never use Golden Set labels.
Return exactly 17 fields in JSON with these exact keys:
Master ID, Experience, Repeat Behaviour, 90-Day Eligibility, Demand Trigger, Alternative Provider,
Standardised Barrier, Standardised Driver, Unmet Need, City, City Tier, Household Type,
Acquisition Channel, Product Controllability, Evidence Confidence, AI Reasoning, Data Quality Flag'''


def get_api_key(session=None):
    if session:
        key=session.get('gemini_key')
        if key:
            return key
    try:
        import streamlit as st
        key=st.secrets.get('GEMINI_API_KEY') if hasattr(st, 'secrets') else None
        if key:
            return key
    except Exception:
        pass
    return os.getenv('GEMINI_API_KEY')


def test_connection(api_key,model):
    if not api_key:
        return False,'No Gemini API key configured.'
    try:
        from google import genai
        client=genai.Client(api_key=api_key)
        response=client.models.generate_content(model=model,contents='Reply with OK only.')
        return True,(getattr(response,'text','') or 'Connected').strip()
    except Exception as exc:
        return False,f'{type(exc).__name__}: {str(exc)[:240]}'



def generate_json(
    api_key,
    model,
    prompt,
    temperature=0,
    response_schema=None
):
    if not api_key:
        raise RuntimeError(
            "Live AI requires a Gemini API key."
        )

    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)

    config = {
        "response_mime_type": "application/json",
        "temperature": temperature
    }

    if response_schema is not None:
        config["response_schema"] = response_schema

    response = client.models.generate_content(
        model=model,
        contents=prompt,
        config=types.GenerateContentConfig(**config)
    )

    text = (getattr(response, "text", "") or "").strip()

    if not text:
        raise ValueError("Gemini returned an empty response.")

    text = re.sub(
        r"^```(?:json)?\s*",
        "",
        text,
        flags=re.IGNORECASE
    )

    text = re.sub(r"\s*```$", "", text)

    try:
        return json.loads(text)
    except json.JSONDecodeError:
        raise ValueError(
            "Gemini returned an invalid JSON response."
        )



def retrieve_evidence(frame, query, limit=8):
    if frame is None or frame.empty:
        return frame

    text_cols = [
        c for c in frame.columns
        if c in (
            "Evidence Statement",
            "Master ID",
            "Original Evidence ID",
            "Source ID",
            "Customer or Record ID",
            "Service Category",
            "Standardised Barrier",
            "Standardised Driver",
            "Repeat Behaviour",
            "Demand Trigger",
            "Unmet Need",
            "Experience",
            "Research Type"
        )
    ]

    stop_words = {
        "the", "what", "why", "how", "which",
        "are", "was", "were", "does", "did",
        "can", "could", "would", "should",
        "and", "for", "from", "with", "that",
        "this", "have", "has", "about", "into",
        "their", "they", "them", "most"
    }

    terms = {
        word
        for word in re.findall(
            r"[a-z0-9]+",
            str(query).lower()
        )
        if len(word) > 2 and word not in stop_words
    }

    synonyms = {
        "retention": [
            "repeat", "rebook", "return", "non-repeat"
        ],
        "quality": [
            "consistency", "professionalism", "service failure"
        ],
        "availability": [
            "scheduling", "waiting", "urgency", "speed"
        ],
        "beauty": [
            "salon", "grooming", "personal care"
        ],
        "grooming": [
            "beauty", "salon", "personal care"
        ],
        "churn": [
            "non-repeat", "alternative", "stopped"
        ],
        "continuity": [
            "same professional", "preferred professional"
        ],
        "satisfied": [
            "positive", "satisfactory", "good experience"
        ],
        "price": [
            "cost", "charges", "expensive", "fee"
        ]
    }

    expanded = set(terms)

    for term in terms:
        expanded.update(synonyms.get(term, []))

    def score(row):
        blob = " ".join(
            str(row.get(c, ""))
            for c in text_cols
        ).lower()

        direct_score = sum(
            3 for term in terms if term in blob
        )

        expanded_score = sum(
            1 for term in expanded - terms
            if term in blob
        )

        return direct_score + expanded_score

    scored = frame.copy()

    scored["_retrieve_score"] = scored.apply(
        score,
        axis=1
    )

    scored = scored[
        scored["_retrieve_score"] > 0
    ]

    return (
        scored
        .sort_values(
            "_retrieve_score",
            ascending=False,
            kind="stable"
        )
        .head(limit)
        .drop(columns=["_retrieve_score"])
    )
