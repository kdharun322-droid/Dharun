import json
import logging
import os
import re
import time
from datetime import datetime
from typing import Dict, List, Optional

import pandas as pd
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from tenacity import RetryError, retry, stop_after_attempt, wait_exponential

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler("skill_mapping.log", encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
logger = logging.getLogger(__name__)


def _format_aws_exception_details(error: Exception) -> str:
    response = getattr(error, "response", None)
    if isinstance(response, dict):
        error_payload = response.get("Error", {})
        error_code = error_payload.get("Code")
        error_message = error_payload.get("Message")
        if error_code or error_message:
            return f"{error.__class__.__name__} | Code={error_code} | Message={error_message}"
    return f"{error.__class__.__name__}: {error}"

DEFAULT_SOURCE = "./input/New AI JSCs- AI led Engg.xlsx"
FALLBACK_SOURCE = "./New AI JSCs- AI led Engg.xlsx"

CONFIG = {
    "output_directory": "./output/",
    "source_file": DEFAULT_SOURCE,
    "sheet_name": "NewGenAI JSC",
    "file_prefix_format": "%Y%m%d_%H%M%S",
    "file_suffix": "GenAI_JSC_Pluralsight_Skills_Mapping",
    "file_extension": ".xlsx",
    "aws_region": os.getenv("AWS_REGION", "us-east-1"),
    "aws_access_key_id": os.getenv("AWS_ACCESS_KEY_ID"),
    "aws_secret_access_key": os.getenv("AWS_SECRET_ACCESS_KEY"),
    "aws_session_token": os.getenv("AWS_SESSION_TOKEN"),
    "aws_bedrock_inference_profile_id": os.getenv("AWS_BEDROCK_INFERENCE_PROFILE_ID", ""),
    "bedrock_model_id": os.getenv(
        "AWS_BEDROCK_MODEL_ID",
        "anthropic.claude-sonnet-4-5-20250929-v1",
    ),
    "anthropic_version": "bedrock-2023-05-31",
    "temperature": 0.3,
    "max_tokens": 4096,
    "top_p": 0.9,
    "top_k": 50,
    "batch_size": 20,
    "rate_limit_delay": 1,
    "enable_cache": True,
    "cache_file": "./cache/pluralsight_mapping_cache.json",
}

SYSTEM_PROMPT = """You are an expert in technical skill taxonomy and learning platform content mapping.
Your task is to map technical skills to Pluralsight-aligned skill names.

CONTEXT:
- You are mapping skills from a Job-Skill-Cluster (JSC) framework to Pluralsight learning paths
- Each skill must be contextualized based on the JOB ROLE and SKILL CLUSTER it belongs to
- The output should be actionable learning path names that would appear on Pluralsight

RULES FOR MAPPING:
1. The Pluralsight skill name must be SPECIFIC and ACTIONABLE (not generic)
2. It must reflect the JOB ROLE context:
   - Gen AI Engineer → Action verbs: "Building", "Developing", "Implementing", "Creating"
   - Solution Architect → Design verbs: "Designing", "Architecting", "Solution Design for"
   - Technical Architect → Architecture verbs: "Technical Architecture with", "Platform Design with"
   - Enterprise Architect → Strategy verbs: "Enterprise Strategy for", "Governance of", "Platform Architecture for"
   - DevOps Engineer → Operations verbs: "Automating", "Deploying", "CI/CD with", "Pipeline Automation with"
   - Site Reliability Engineer → Reliability verbs: "Monitoring with", "Observability with", "Reliability Engineering with"
   - Test Engineer/Architect → Quality verbs: "Testing with", "Quality Assurance with", "Test Automation with"
   - AI Assurance Engineer → Trust verbs: "Evaluating", "Validating", "Red Teaming with"
   - Integration Engineer → Integration verbs: "Integrating", "Connecting", "API Orchestration with"
   - Data Engineer → Data verbs: "Data Pipeline with", "ETL with", "Data Engineering with"
   - Mainframe Engineer → Legacy verbs: "Mainframe Development with", "Modernizing with"
   - Information/Data Architect → Architecture verbs: "Data Architecture with", "Data Modeling with"
   - Automation Engineer → Automation verbs: "Automating Tests with", "AI-Led Automation with"

3. It must reflect the SKILL CLUSTER context (cloud platform, specialization area):
   - AWS clusters → Include "on AWS" or "with AWS"
   - Azure clusters → Include "on Azure" or "with Azure"
   - GCP clusters → Include "on Google Cloud" or "with GCP"
   - Cloud Native → Include "Cloud Native" context
   - GenAI/Agentic → Include AI/GenAI context

4. Keep names concise (max 8-10 words)
5. Use industry-standard terminology aligned with Pluralsight course naming conventions
6. Avoid redundancy - don't repeat the platform name if already contextually clear

OUTPUT FORMAT:
Return ONLY a valid JSON object with this structure:
{
  "mappings": [
    {
      "skill_name": "original skill name",
            "pluralsight_skill": "mapped Pluralsight-aligned skill name",
            "technology_tool_stack": "primary technologies/tools/frameworks (comma-separated if multiple)"
    }
  ]
}
"""

BATCH_PROMPT_TEMPLATE = """Map the following skills to Pluralsight-aligned skill names.

JOB ROLE: {job_role}
SKILL CLUSTER: {skill_cluster}

SKILLS TO MAP:
{skills_list}

Remember:
- Contextualize for the "{job_role}" role (use appropriate action verbs)
- Contextualize for the "{skill_cluster}" cluster (include platform/specialization context)
- Keep names concise, actionable, and aligned with Pluralsight naming conventions
- Populate technology_tool_stack with one or more relevant tools/technologies/frameworks
- Return ONLY valid JSON object with "mappings" array

OUTPUT:"""

JSON_REPAIR_PROMPT_TEMPLATE = """You previously returned an invalid response that failed JSON parsing.

Task:
- Convert the content below into a valid JSON object only.
- Keep only the required structure:
{
    "mappings": [
        {
            "skill_name": "...",
            "pluralsight_skill": "...",
            "technology_tool_stack": "..."
        }
    ]
}
- Do not include markdown, code fences, comments, explanations, or extra keys.
- Preserve as many valid mapping pairs as possible.

INVALID_RESPONSE:
{raw_response}

Return only valid JSON."""


class BedrockClaudeClient:
    def __init__(self, config: Dict):
        self.config = config
        self.client = self._create_client()
        self.total_api_calls = 0
        self.total_input_tokens = 0
        self.total_output_tokens = 0

    def _create_client(self):
        import boto3

        session_kwargs = {"region_name": self.config["aws_region"]}
        if self.config.get("aws_access_key_id"):
            session_kwargs["aws_access_key_id"] = self.config["aws_access_key_id"]
            session_kwargs["aws_secret_access_key"] = self.config["aws_secret_access_key"]
            if self.config.get("aws_session_token"):
                session_kwargs["aws_session_token"] = self.config["aws_session_token"]

        session = boto3.Session(**session_kwargs)
        self.model_registry_client = session.client("bedrock", region_name=self.config["aws_region"])
        client = session.client("bedrock-runtime", region_name=self.config["aws_region"])
        self.config["bedrock_model_id"] = self._resolve_model_or_profile_id(self.config["bedrock_model_id"])
        logger.info("✅ AWS Bedrock client initialized | Region: %s", self.config["aws_region"])
        logger.info("   Model: %s", self.config["bedrock_model_id"])
        return client

    def _resolve_model_or_profile_id(self, requested_model_id: str) -> str:
        explicit_profile_id = str(self.config.get("aws_bedrock_inference_profile_id", "")).strip()
        if explicit_profile_id:
            logger.info("Using explicit Bedrock inference profile ID from environment.")
            return explicit_profile_id

        model_id = self._resolve_model_id(requested_model_id)
        profile_id = self._find_inference_profile_for_model(model_id)
        if profile_id:
            logger.info("Using Bedrock inference profile '%s' for model '%s'.", profile_id, model_id)
            return profile_id

        return model_id

    def _resolve_model_id(self, requested_model_id: str) -> str:
        requested = str(requested_model_id or "").strip()
        if not requested:
            return requested_model_id

        candidate_ids: List[str] = [requested]
        if requested.startswith("global."):
            candidate_ids.append(requested.replace("global.", "", 1))
        else:
            candidate_ids.append(f"global.{requested}")

        try:
            response = self.model_registry_client.list_foundation_models(byProvider="Anthropic")
            summaries = response.get("modelSummaries", [])
            available_ids = [str(item.get("modelId", "")) for item in summaries if item.get("modelId")]

            for candidate in candidate_ids:
                if candidate in available_ids:
                    return candidate

            preferred_fragments = [
                "claude-sonnet-4-5",
                "claude-sonnet-4",
                "claude-3-7-sonnet",
                "claude-3-5-sonnet",
                "claude-sonnet",
            ]
            for fragment in preferred_fragments:
                for model_id in available_ids:
                    if fragment in model_id:
                        logger.warning(
                            "Configured model '%s' unavailable. Auto-selected '%s'.",
                            requested,
                            model_id,
                        )
                        return model_id

            if available_ids:
                logger.warning(
                    "Configured model '%s' unavailable. Falling back to first Anthropic model '%s'.",
                    requested,
                    available_ids[0],
                )
                return available_ids[0]

            logger.warning(
                "No Anthropic foundation models returned by Bedrock list API; keeping configured model '%s'.",
                requested,
            )
            return requested
        except Exception as error:
            logger.warning(
                "Unable to auto-resolve Bedrock model id; keeping '%s'. Details: %s",
                requested,
                _format_aws_exception_details(error),
            )
            return requested

    def _find_inference_profile_for_model(self, model_id: str) -> Optional[str]:
        normalized_model_id = str(model_id or "").strip().replace("global.", "")
        if not normalized_model_id:
            return None

        try:
            response = self.model_registry_client.list_inference_profiles(maxResults=100)
            summaries = response.get("inferenceProfileSummaries", [])

            for summary in summaries:
                if summary.get("status") != "ACTIVE":
                    continue

                profile_id = str(summary.get("inferenceProfileId", ""))
                profile_arn = str(summary.get("inferenceProfileArn", ""))
                model_arns = [str(item.get("modelArn", "")) for item in summary.get("models", [])]

                if normalized_model_id in profile_id or normalized_model_id in profile_arn:
                    return profile_id

                if any(normalized_model_id in model_arn for model_arn in model_arns):
                    return profile_id

            if "claude-sonnet-4-5" in normalized_model_id:
                for summary in summaries:
                    profile_id = str(summary.get("inferenceProfileId", ""))
                    if "claude-sonnet-4-5" in profile_id and summary.get("status") == "ACTIVE":
                        return profile_id

            preferred_profile_fragments = [
                "claude-sonnet",
                "claude-3-5-haiku",
                "claude-3-haiku",
            ]
            active_profiles = [
                str(summary.get("inferenceProfileId", ""))
                for summary in summaries
                if summary.get("status") == "ACTIVE" and summary.get("inferenceProfileId")
            ]
            for fragment in preferred_profile_fragments:
                for profile_id in active_profiles:
                    if fragment in profile_id:
                        logger.warning(
                            "No direct inference profile found for '%s'. Falling back to available profile '%s'.",
                            normalized_model_id,
                            profile_id,
                        )
                        return profile_id

            return None
        except Exception as error:
            logger.warning(
                "Unable to list Bedrock inference profiles. Continuing with model id '%s'. Details: %s",
                normalized_model_id,
                _format_aws_exception_details(error),
            )
            return None

    @retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, min=2, max=60))
    def invoke(self, system_prompt: str, user_prompt: str) -> str:
        request_body = {
            "anthropic_version": self.config["anthropic_version"],
            "max_tokens": self.config["max_tokens"],
            "temperature": self.config["temperature"],
            "top_p": self.config["top_p"],
            "top_k": self.config["top_k"],
            "system": system_prompt,
            "messages": [{"role": "user", "content": user_prompt}],
        }

        try:
            response = self.client.invoke_model(
                modelId=self.config["bedrock_model_id"],
                contentType="application/json",
                accept="application/json",
                body=json.dumps(request_body),
            )
            response_body = json.loads(response["body"].read())

            output_text = ""
            for content_block in response_body.get("content", []):
                if content_block.get("type") == "text":
                    output_text += content_block.get("text", "")

            usage = response_body.get("usage", {})
            self.total_input_tokens += usage.get("input_tokens", 0)
            self.total_output_tokens += usage.get("output_tokens", 0)
            self.total_api_calls += 1
            return output_text
        except self.client.exceptions.ThrottlingException:
            logger.warning("⚠️ Throttled by Bedrock. Retrying...")
            raise
        except self.client.exceptions.ModelTimeoutException:
            logger.warning("⚠️ Model timeout. Retrying...")
            raise
        except Exception as error:
            logger.error("❌ Bedrock invocation failed: %s", _format_aws_exception_details(error))
            raise

    def get_usage_summary(self) -> Dict:
        return {
            "total_api_calls": self.total_api_calls,
            "total_input_tokens": self.total_input_tokens,
            "total_output_tokens": self.total_output_tokens,
            "total_tokens": self.total_input_tokens + self.total_output_tokens,
        }


class CacheManager:
    def __init__(self, cache_file: str, enabled: bool = True):
        self.cache_file = cache_file
        self.enabled = enabled
        self.cache = self._load_cache()
        self.hits = 0
        self.misses = 0

    def _load_cache(self) -> Dict:
        if not self.enabled:
            return {}
        if os.path.exists(self.cache_file):
            try:
                with open(self.cache_file, "r", encoding="utf-8") as f:
                    cache_data = json.load(f)
                    logger.info("Cache loaded: %s entries", len(cache_data))
                    return cache_data
            except (json.JSONDecodeError, OSError):
                return {}
        return {}

    def save_cache(self):
        if not self.enabled:
            return
        os.makedirs(os.path.dirname(self.cache_file), exist_ok=True)
        with open(self.cache_file, "w", encoding="utf-8") as f:
            json.dump(self.cache, f, indent=2, ensure_ascii=False)

    def get(self, key: str) -> Optional[Dict[str, str]]:
        if not self.enabled:
            return None
        result = self.cache.get(key)
        if result:
            self.hits += 1
        else:
            self.misses += 1

        if isinstance(result, str):
            return {
                "pluralsight_skill": result,
                "technology_tool_stack": "",
            }

        if isinstance(result, dict):
            mapped_skill = str(result.get("pluralsight_skill", "")).strip()
            technology_stack = str(result.get("technology_tool_stack", "")).strip()
            if mapped_skill:
                return {
                    "pluralsight_skill": mapped_skill,
                    "technology_tool_stack": technology_stack,
                }

        return result

    def set(self, key: str, value: Dict[str, str]):
        if self.enabled:
            self.cache[key] = value

    def generate_key(self, job_role: str, skill_cluster: str, skill_name: str) -> str:
        return f"{job_role}||{skill_cluster}||{skill_name}"


class PluralSightSkillMapper:
    def __init__(self, config: Dict):
        self.config = config
        self.llm_client = BedrockClaudeClient(config)
        self.cache = CacheManager(config["cache_file"], config["enable_cache"])

    def _extract_balanced_json_blocks(self, text: str, open_char: str, close_char: str) -> List[str]:
        blocks: List[str] = []
        depth = 0
        start_idx: Optional[int] = None
        in_string = False
        escaped = False

        for idx, char in enumerate(text):
            if in_string:
                if escaped:
                    escaped = False
                elif char == "\\":
                    escaped = True
                elif char == '"':
                    in_string = False
                continue

            if char == '"':
                in_string = True
                continue

            if char == open_char:
                if depth == 0:
                    start_idx = idx
                depth += 1
            elif char == close_char and depth > 0:
                depth -= 1
                if depth == 0 and start_idx is not None:
                    blocks.append(text[start_idx : idx + 1])
                    start_idx = None

        return blocks

    def _extract_json_candidates(self, response: str) -> List[str]:
        candidates: List[str] = []
        trimmed = response.strip()
        if trimmed:
            candidates.append(trimmed)

        fenced_blocks = re.findall(r"```(?:json)?\s*([\s\S]*?)```", response, flags=re.IGNORECASE)
        for block in fenced_blocks:
            candidate = block.strip()
            if candidate:
                candidates.append(candidate)

        candidates.extend(self._extract_balanced_json_blocks(response, "{", "}"))
        candidates.extend(self._extract_balanced_json_blocks(response, "[", "]"))

        unique_candidates: List[str] = []
        seen = set()
        for candidate in candidates:
            normalized = candidate.strip()
            if normalized and normalized not in seen:
                seen.add(normalized)
                unique_candidates.append(normalized)
        return unique_candidates

    def _extract_mappings_from_parsed_json(self, parsed_json: object) -> List[Dict]:
        if isinstance(parsed_json, dict):
            if "mappings" in parsed_json and isinstance(parsed_json["mappings"], list):
                return [item for item in parsed_json["mappings"] if isinstance(item, dict)]

            for value in parsed_json.values():
                if isinstance(value, list) and value and all(isinstance(item, dict) for item in value):
                    return value

        if isinstance(parsed_json, list) and all(isinstance(item, dict) for item in parsed_json):
            return parsed_json

        return []

    def _parse_llm_response(self, response: str) -> List[Dict]:
        for candidate in self._extract_json_candidates(response):
            try:
                parsed = json.loads(candidate)
            except json.JSONDecodeError:
                continue

            mappings = self._extract_mappings_from_parsed_json(parsed)
            if mappings:
                return mappings

        logger.error("❌ Failed to parse LLM response | Preview: %s", response[:300].replace("\n", " "))
        return []

    def _repair_llm_response_json(self, response: str) -> List[Dict]:
        repair_prompt = JSON_REPAIR_PROMPT_TEMPLATE.format(raw_response=response[:12000])
        try:
            repaired_response = self.llm_client.invoke(SYSTEM_PROMPT, repair_prompt)
            repaired_mappings = self._parse_llm_response(repaired_response)
            if repaired_mappings:
                logger.info("✅ Recovered mappings via JSON repair retry")
            return repaired_mappings
        except Exception as error:
            logger.error("JSON repair retry failed: %s", _format_aws_exception_details(error))
            return []

    def map_batch(self, job_role: str, skill_cluster: str, skills: List[str]) -> Dict[str, Dict[str, str]]:
        uncached_skills: List[str] = []
        cached_results: Dict[str, Dict[str, str]] = {}

        for skill in skills:
            cache_key = self.cache.generate_key(job_role, skill_cluster, skill)
            cached_value = self.cache.get(cache_key)
            if cached_value and cached_value.get("pluralsight_skill"):
                cached_results[skill] = cached_value
            else:
                uncached_skills.append(skill)

        if not uncached_skills:
            return cached_results

        skills_formatted = "\n".join([f"  {i + 1}. {skill}" for i, skill in enumerate(uncached_skills)])
        user_prompt = BATCH_PROMPT_TEMPLATE.format(
            job_role=job_role,
            skill_cluster=skill_cluster,
            skills_list=skills_formatted,
        )

        try:
            response = self.llm_client.invoke(SYSTEM_PROMPT, user_prompt)
            mappings = self._parse_llm_response(response)
            if not mappings:
                logger.warning("Attempting one-time JSON repair retry for unparsable LLM output")
                mappings = self._repair_llm_response_json(response)

            llm_results: Dict[str, Dict[str, str]] = {}
            for mapping in mappings:
                skill_name = str(mapping.get("skill_name", "")).strip()
                pluralsight_skill = str(mapping.get("pluralsight_skill", "")).strip()
                technology_tool_stack = str(mapping.get("technology_tool_stack", "")).strip()
                if skill_name and pluralsight_skill:
                    matched_skill = self._find_matching_skill(skill_name, uncached_skills)
                    if matched_skill:
                        llm_results[matched_skill] = {
                            "pluralsight_skill": pluralsight_skill,
                            "technology_tool_stack": technology_tool_stack,
                        }
                        cache_key = self.cache.generate_key(job_role, skill_cluster, matched_skill)
                        self.cache.set(cache_key, llm_results[matched_skill])

            unmapped = [s for s in uncached_skills if s not in llm_results]
            for skill in unmapped:
                fallback = self._generate_fallback(job_role, skill_cluster, skill)
                fallback_stack = self._generate_stack_fallback(skill_cluster)
                llm_results[skill] = {
                    "pluralsight_skill": fallback,
                    "technology_tool_stack": fallback_stack,
                }
                cache_key = self.cache.generate_key(job_role, skill_cluster, skill)
                self.cache.set(cache_key, llm_results[skill])

            return {**cached_results, **llm_results}
        except Exception as error:
            root_error: Exception = error
            if isinstance(error, RetryError):
                last_attempt = getattr(error, "last_attempt", None)
                if last_attempt is not None:
                    attempt_error = last_attempt.exception()
                    if attempt_error is not None:
                        root_error = attempt_error

            logger.error("LLM call failed: %s", _format_aws_exception_details(root_error))
            fallback_results = {
                skill: {
                    "pluralsight_skill": self._generate_fallback(job_role, skill_cluster, skill),
                    "technology_tool_stack": self._generate_stack_fallback(skill_cluster),
                }
                for skill in uncached_skills
            }
            return {**cached_results, **fallback_results}

    def _generate_stack_fallback(self, skill_cluster: str) -> str:
        cluster_lower = str(skill_cluster).lower()
        if "aws" in cluster_lower:
            return "AWS"
        if "azure" in cluster_lower:
            return "Azure"
        if "gcp" in cluster_lower or "google cloud" in cluster_lower:
            return "GCP"
        if "kubernetes" in cluster_lower:
            return "Kubernetes"
        if "data" in cluster_lower:
            return "Data Engineering Tools"
        if "genai" in cluster_lower or "agentic" in cluster_lower:
            return "GenAI Tools"
        return ""

    def _find_matching_skill(self, returned_name: str, original_skills: List[str]) -> Optional[str]:
        returned_lower = returned_name.strip().lower()

        for skill in original_skills:
            if skill.strip().lower() == returned_lower:
                return skill

        for skill in original_skills:
            skill_lower = skill.strip().lower()
            if skill_lower in returned_lower or returned_lower in skill_lower:
                return skill

        for skill in original_skills:
            skill_words = set(skill.strip().lower().replace(".", "").replace("/", " ").split())
            returned_words = set(returned_lower.replace(".", "").replace("/", " ").split())
            if len(skill_words & returned_words) >= max(1, len(skill_words) - 1):
                return skill

        return None

    def _generate_fallback(self, job_role: str, skill_cluster: str, skill_name: str) -> str:
        role_prefix_map = {
            "gen ai engineer": "Building with",
            "solution architect": "Architecting Solutions with",
            "technical architect": "Technical Architecture -",
            "enterprise architect": "Enterprise Strategy -",
            "devops engineer": "DevOps Automation with",
            "site reliability engineer": "SRE Operations -",
            "test engineer": "Testing with",
            "test specialist": "Specialized Testing -",
            "test architect": "Test Architecture -",
            "integration engineer": "Integration Development with",
            "mainframe engineer": "Mainframe Engineering -",
            "data engineer": "Data Engineering with",
            "information / data architect": "Data Architecture -",
            "automation engineer": "Automation Engineering with",
            "ai assurance engineer": "AI Assurance -",
            "ai legal and compliance specialist": "AI Compliance -",
        }

        prefix = "Working with"
        role_l = job_role.lower().strip()
        for role_key, role_prefix in role_prefix_map.items():
            if role_key in role_l or role_l in role_key:
                prefix = role_prefix
                break

        cluster_lower = skill_cluster.lower()
        platform_suffix = ""
        if "aws" in cluster_lower:
            platform_suffix = " on AWS"
        elif "azure" in cluster_lower:
            platform_suffix = " on Azure"
        elif "gcp" in cluster_lower or "google cloud" in cluster_lower:
            platform_suffix = " on GCP"
        elif "cloud native" in cluster_lower:
            platform_suffix = " (Cloud Native)"

        return f"{prefix} {skill_name}{platform_suffix}"

    def get_usage_summary(self) -> Dict:
        return {
            **self.llm_client.get_usage_summary(),
            "cache_hits": self.cache.hits,
            "cache_misses": self.cache.misses,
        }

    def save_cache(self):
        self.cache.save_cache()


class DataLoader:
    def __init__(self, config: Dict):
        self.config = config

    def _resolve_source_file(self) -> str:
        configured = self.config["source_file"]
        if os.path.exists(configured):
            return configured
        if os.path.exists(FALLBACK_SOURCE):
            logger.warning("Configured source not found, using fallback: %s", FALLBACK_SOURCE)
            return FALLBACK_SOURCE
        return configured

    def load_data(self) -> pd.DataFrame:
        source_file = self._resolve_source_file()
        logger.info("Source: %s", source_file)
        requested_sheet = self.config["sheet_name"]
        try:
            df = pd.read_excel(source_file, sheet_name=requested_sheet, engine="openpyxl")
        except ValueError as error:
            if "Worksheet named" not in str(error):
                raise

            excel_file = pd.ExcelFile(source_file, engine="openpyxl")
            available_sheets = excel_file.sheet_names
            normalized_map = {sheet.strip().lower(): sheet for sheet in available_sheets}
            resolved_sheet = normalized_map.get(str(requested_sheet).strip().lower())

            if resolved_sheet is None and available_sheets:
                resolved_sheet = available_sheets[0]
                logger.warning(
                    "Requested sheet '%s' not found. Falling back to first sheet: '%s'",
                    requested_sheet,
                    resolved_sheet,
                )
            else:
                logger.warning(
                    "Requested sheet '%s' not found. Using matching sheet: '%s'",
                    requested_sheet,
                    resolved_sheet,
                )

            df = pd.read_excel(source_file, sheet_name=resolved_sheet, engine="openpyxl")

        col_mapping: Dict[str, str] = {}
        for col in df.columns:
            col_str = str(col).strip().lower()
            if "job" in col_str and "name" in col_str:
                col_mapping["Job Name"] = col
            elif "skill cluster" in col_str or "cluster name" in col_str:
                col_mapping["Skill Cluster Name"] = col
            elif "skill name" in col_str or ("skill" in col_str and "cluster" not in col_str):
                col_mapping["Skill Name"] = col
            elif any(keyword in col_str for keyword in ["technology", "tool", "stack", "framework", "platform"]):
                col_mapping["Technology/Tool Stack"] = col

        required_columns = {"Job Name", "Skill Cluster Name", "Skill Name"}
        if required_columns.issubset(col_mapping.keys()):
            df = df.rename(columns={v: k for k, v in col_mapping.items()})
            selected_columns = ["Job Name", "Skill Cluster Name", "Skill Name"]
            if "Technology/Tool Stack" in df.columns:
                selected_columns.append("Technology/Tool Stack")
            df = df[selected_columns]
        else:
            df = df.iloc[:, 0:3]
            df.columns = ["Job Name", "Skill Cluster Name", "Skill Name"]
            df["Technology/Tool Stack"] = ""

        if "Technology/Tool Stack" not in df.columns:
            df["Technology/Tool Stack"] = ""

        df = df.dropna(subset=["Job Name", "Skill Cluster Name", "Skill Name"])
        for col in ["Job Name", "Skill Cluster Name", "Skill Name"]:
            df[col] = df[col].astype(str).str.strip()
            df = df[df[col] != ""]

        df["Technology/Tool Stack"] = df["Technology/Tool Stack"].fillna("").astype(str).str.strip()

        df = df.drop_duplicates().reset_index(drop=True)
        logger.info("Loaded %s records", len(df))
        return df


class ExcelGenerator:
    def __init__(self, config: Dict):
        self.config = config

    def generate(self, df: pd.DataFrame) -> str:
        os.makedirs(self.config["output_directory"], exist_ok=True)
        timestamp = datetime.now().strftime(self.config["file_prefix_format"])
        filename = f"{timestamp}_{self.config['file_suffix']}{self.config['file_extension']}"
        filepath = os.path.join(self.config["output_directory"], filename)

        wb = Workbook()
        ws = wb.active
        ws.title = "Pluralsight Skills Mapping"

        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        data_font = Font(name="Calibri", size=10)
        data_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        thin_border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        )

        role_colors = {
            "gen ai engineer": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
            "solution architect": PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid"),
            "technical architect": PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
            "enterprise architect": PatternFill(start_color="E4DFEC", end_color="E4DFEC", fill_type="solid"),
            "devops engineer": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            "site reliability": PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid"),
            "test": PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid"),
            "integration engineer": PatternFill(start_color="DAF2E9", end_color="DAF2E9", fill_type="solid"),
            "mainframe": PatternFill(start_color="F2DCDB", end_color="F2DCDB", fill_type="solid"),
            "data engineer": PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid"),
            "data architect": PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid"),
            "assurance": PatternFill(start_color="FDE9D9", end_color="FDE9D9", fill_type="solid"),
            "automation": PatternFill(start_color="EBF1DE", end_color="EBF1DE", fill_type="solid"),
            "compliance": PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"),
        }

        headers = [
            "Job Name",
            "Skill Cluster Name",
            "Skill Name",
            "Technology/Tool Stack",
            "Pluralsight Aligned Skill",
        ]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        for row_idx, row in df.iterrows():
            excel_row = row_idx + 2
            values = [
                row["Job Name"],
                row["Skill Cluster Name"],
                row["Skill Name"],
                row.get("Technology/Tool Stack", ""),
                row["Pluralsight Aligned Skill"],
            ]
            for col_idx, value in enumerate(values, 1):
                cell = ws.cell(row=excel_row, column=col_idx, value=value)
                cell.font = data_font
                cell.alignment = data_alignment
                cell.border = thin_border

                job_role_lower = str(row["Job Name"]).lower()
                for role_key, fill in role_colors.items():
                    if role_key in job_role_lower:
                        cell.fill = fill
                        break

        ws.column_dimensions["A"].width = 32
        ws.column_dimensions["B"].width = 48
        ws.column_dimensions["C"].width = 55
        ws.column_dimensions["D"].width = 45
        ws.column_dimensions["E"].width = 65
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        self._add_summary_sheet(wb, df)
        wb.save(filepath)
        logger.info("Excel file saved: %s", filepath)
        return filepath

    def _add_summary_sheet(self, wb: Workbook, df: pd.DataFrame):
        ws = wb.create_sheet(title="Summary")
        title_font = Font(size=14, bold=True, color="2F5496")
        section_font = Font(size=11, bold=True)

        ws["A1"] = "GenAI JSC → Pluralsight Skills Mapping Summary"
        ws["A1"].font = title_font
        ws["A3"] = "Generated On:"
        ws["B3"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ws["A4"] = "Model Used:"
        ws["B4"] = CONFIG["bedrock_model_id"]
        ws["A5"] = "Total Skills Mapped:"
        ws["B5"] = len(df)

        ws["A7"] = "📊 Skills by Job Role"
        ws["A7"].font = section_font

        role_counts = df["Job Name"].value_counts()
        row_num = 8
        for role, count in role_counts.items():
            ws[f"A{row_num}"] = role
            ws[f"B{row_num}"] = int(count)
            row_num += 1

        row_num += 1
        ws[f"A{row_num}"] = "📊 Skills by Skill Cluster"
        ws[f"A{row_num}"].font = section_font
        row_num += 1

        cluster_counts = df["Skill Cluster Name"].value_counts()
        for cluster, count in cluster_counts.items():
            ws[f"A{row_num}"] = cluster
            ws[f"B{row_num}"] = int(count)
            row_num += 1

        if "Technology/Tool Stack" in df.columns:
            row_num += 1
            ws[f"A{row_num}"] = "📊 Skills by Technology/Tool Stack"
            ws[f"A{row_num}"].font = section_font
            row_num += 1

            stack_series = df["Technology/Tool Stack"].fillna("").astype(str).str.strip()
            stack_tokens: List[str] = []
            for value in stack_series:
                if not value:
                    continue
                parts = [part.strip() for part in re.split(r"[,;/|]", value) if part.strip()]
                if parts:
                    stack_tokens.extend(parts)
                else:
                    stack_tokens.append(value)

            if stack_tokens:
                stack_counts = pd.Series(stack_tokens).value_counts()
                for stack_name, count in stack_counts.items():
                    ws[f"A{row_num}"] = stack_name
                    ws[f"B{row_num}"] = int(count)
                    row_num += 1

        ws.column_dimensions["A"].width = 55
        ws.column_dimensions["B"].width = 25


class SkillMappingOrchestrator:
    def __init__(self, config: Dict):
        self.config = config
        self.data_loader = DataLoader(config)
        self.skill_mapper = PluralSightSkillMapper(config)
        self.excel_generator = ExcelGenerator(config)

    def run(self) -> str:
        logger.info("=" * 70)
        logger.info("GenAI JSC → Pluralsight Skills Mapping Pipeline")
        logger.info("Model: %s", self.config["bedrock_model_id"])
        logger.info("=" * 70)

        start_time = time.time()
        df = self.data_loader.load_data()

        grouped = df.groupby(["Job Name", "Skill Cluster Name"])
        pluralsight_skills = [None] * len(df)
        technology_stacks = [None] * len(df)

        for group_idx, ((job_role, skill_cluster), group) in enumerate(grouped, start=1):
            logger.info("[%s/%s] %s | %s", group_idx, len(grouped), job_role, skill_cluster)

            skills_list = group["Skill Name"].tolist()
            indices = group.index.tolist()
            all_mappings: Dict[str, Dict[str, str]] = {}

            for batch_start in range(0, len(skills_list), self.config["batch_size"]):
                batch_end = min(batch_start + self.config["batch_size"], len(skills_list))
                batch = skills_list[batch_start:batch_end]
                batch_mappings = self.skill_mapper.map_batch(job_role, skill_cluster, batch)
                all_mappings.update(batch_mappings)
                if batch_end < len(skills_list):
                    time.sleep(self.config["rate_limit_delay"])

            for skill, idx in zip(skills_list, indices):
                mapped_entry = all_mappings.get(skill)
                if mapped_entry:
                    pluralsight_skills[idx] = mapped_entry.get("pluralsight_skill")
                    technology_stacks[idx] = mapped_entry.get("technology_tool_stack", "")
                else:
                    pluralsight_skills[idx] = self.skill_mapper._generate_fallback(job_role, skill_cluster, skill)
                    technology_stacks[idx] = self.skill_mapper._generate_stack_fallback(skill_cluster)

            time.sleep(self.config["rate_limit_delay"])

        df["Pluralsight Aligned Skill"] = pluralsight_skills

        null_count = df["Pluralsight Aligned Skill"].isna().sum()
        if null_count > 0:
            df["Pluralsight Aligned Skill"] = df.apply(
                lambda row: row["Pluralsight Aligned Skill"]
                if pd.notna(row["Pluralsight Aligned Skill"])
                else f"Working with {row['Skill Name']}",
                axis=1,
            )

        df["Technology/Tool Stack"] = technology_stacks
        df["Technology/Tool Stack"] = df["Technology/Tool Stack"].fillna("").astype(str).str.strip()

        output_path = self.excel_generator.generate(df)
        self.skill_mapper.save_cache()

        elapsed = time.time() - start_time
        usage = self.skill_mapper.get_usage_summary()
        logger.info("Output File: %s", output_path)
        logger.info("Total Records: %s", len(df))
        logger.info("API Calls: %s", usage["total_api_calls"])
        logger.info("Total Tokens: %s", usage["total_tokens"])
        logger.info("Time Elapsed: %.2f seconds", elapsed)
        return output_path


def main():
    print(
        """
╔══════════════════════════════════════════════════════════════╗
║  GenAI JSC → Pluralsight Skills Mapping Generator           ║
║  Model: Claude Sonnet 4.5 (AWS Bedrock)                    ║
║  anthropic.claude-sonnet-4-5-20250929-v1                   ║
╚══════════════════════════════════════════════════════════════╝
"""
    )

    has_explicit_creds = bool(CONFIG.get("aws_access_key_id"))
    if not has_explicit_creds:
        try:
            import boto3

            sts = boto3.client("sts")
            identity = sts.get_caller_identity()
            logger.info("AWS Identity: %s", identity.get("Arn", "Unknown"))
        except Exception as error:
            logger.error("No AWS credentials found: %s", error)
            logger.info("Configure via .env, aws configure, AWS_PROFILE, or IAM role.")
            return

    if not os.path.exists(CONFIG["source_file"]) and not os.path.exists(FALLBACK_SOURCE):
        logger.error("Source file not found. Expected one of:")
        logger.error("  %s", CONFIG["source_file"])
        logger.error("  %s", FALLBACK_SOURCE)
        os.makedirs(os.path.dirname(CONFIG["source_file"]), exist_ok=True)
        return

    os.makedirs(CONFIG["output_directory"], exist_ok=True)
    os.makedirs(os.path.dirname(CONFIG["cache_file"]), exist_ok=True)

    try:
        output_file = SkillMappingOrchestrator(CONFIG).run()
        print(f"\n🎉 SUCCESS! Output file: {output_file}\n")
    except Exception:
        logger.exception("Pipeline failed")
        raise


if __name__ == "__main__":
    main()
