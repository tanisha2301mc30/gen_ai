# Sends per-feature summary to Claude with prompt caching, returns structured recommendations

import json
import logging
from dataclasses import dataclass
import anthropic
from config.settings import settings

logger = logging.getLogger(__name__)

SKILL_INSTRUCTIONS = """You are an LLM cost optimization expert for Sprinklr, an enterprise SaaS platform.
Sprinklr features call LLMs (claude-haiku, gpt-4o, gemini, etc.) for tasks like summarization,
smart replies, keyword extraction, and sentiment analysis.
You receive an aggregated usage summary for ONE feature and must return optimization recommendations.

RULES:
- Reference actual numbers from the data (e.g. "avg_input_tokens of 24864")
- Every recommendation must be a concrete implementable action
- Do not invent fields not present in the data
- Return max 10 recommendations, highest impact first
- Return ONLY a valid JSON array, no text outside it

OUTPUT FORMAT — each item must have exactly these keys:
{
  "feature": "feature name from data",
  "issue": "one sentence with actual numbers from the data",
  "recommendation": "one concrete actionable fix",
  "estimated_savings_pct": 25,
  "priority": "HIGH",
  "category": "PROMPT_COMPRESSION"
}

Valid categories: MODEL_SELECTION, PROMPT_COMPRESSION, ERROR_REDUCTION, CACHING, OUTPUT_TRIMMING, LATENCY, CONFIG
Valid priorities: HIGH (>30% saving), MEDIUM (10-30%), LOW (<10%)

DATA NOTES:
- avg_input_tokens > 5000 is high — likely redundant context
- avg_max_tokens >> avg_actual_output means max_tokens misconfigured
- Models cheapest to most expensive: claude-haiku < claude-sonnet < claude-opus < gpt-4o
- duplicate_requests > 0 means add response caching
- finish_reason = 'length' means output was cut off — max_tokens too low
- failed requests waste input tokens — those tokens are charged even on failure
- low cache_hit_rate_pct means prompt caching is not being used
"""

@dataclass
class Recommendation:
    feature:               str
    issue:                 str
    recommendation:        str
    estimated_savings_pct: float
    priority:              str
    category:              str

class ClaudeClient:

    def __init__(self):
        self._client = anthropic.Anthropic(api_key=settings.ANTHROPIC_API_KEY)

    def get_recommendations(self, summary: dict) -> list[Recommendation]:
        if not settings.ANTHROPIC_API_KEY:
            logger.warning("ANTHROPIC_API_KEY not set — skipping Claude analysis")
            return []

        logger.info("Calling Claude (prompt caching ON)...")
        response = self._client.messages.create(
            model=settings.CLAUDE_MODEL,
            max_tokens=2000,
            extra_headers={"anthropic-beta": "prompt-caching-2024-07-31"},
            # SKILL_INSTRUCTIONS is static — cached by Anthropic for 5 min
            system=[{
                "type": "text",
                "text": SKILL_INSTRUCTIONS,
                "cache_control": {"type": "ephemeral"}
            }],
            # live analytics data — not cached, changes per feature per run
            messages=[{
                "role": "user",
                "content": [{
                    "type": "text",
                    "text": f"Analyze this feature summary and return recommendations:\n\n{json.dumps(summary, indent=2, default=str)}"
                }]
            }]
        )

        usage = response.usage
        cache_read    = getattr(usage, "cache_read_input_tokens", 0)
        cache_created = getattr(usage, "cache_creation_input_tokens", 0)
        if cache_read > 0:
            logger.info(f"Cache HIT — saved ~{int(cache_read * 0.9)} token charges")
        elif cache_created > 0:
            logger.info("Cache CREATED — next call ~65% cheaper")

        return self._parse(response.content[0].text)

    def _parse(self, raw: str) -> list[Recommendation]:
        text = raw.strip()
        if text.startswith("```"):
            text = text.split("```")[1]
            if text.startswith("json"):
                text = text[4:]
        text = text.strip()
        try:
            items = json.loads(text)
        except json.JSONDecodeError as e:
            logger.error(f"Could not parse Claude response: {e}")
            return []
        recs = []
        for item in items:
            try:
                recs.append(Recommendation(
                    feature               = item.get("feature", ""),
                    issue                 = item.get("issue", ""),
                    recommendation        = item.get("recommendation", ""),
                    estimated_savings_pct = float(item.get("estimated_savings_pct", 0)),
                    priority              = item.get("priority", "MEDIUM"),
                    category              = item.get("category", "GENERAL"),
                ))
            except Exception as e:
                logger.warning(f"Skipping item: {e}")
        logger.info(f"Parsed {len(recs)} recommendations")
        return recs
