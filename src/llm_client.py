"""
LLM 客户端：封装 Kimi K2.5 API，提供大纲生成、内容展开、版式选择等能力。
"""
import json
import os
from openai import OpenAI


SYSTEM_PROMPT_TEMPLATE = """你是一个专业的 PPT 内容策划助手。你的任务是根据用户提供的主题或大纲，
生成结构清晰、内容充实的 PPT 大纲和详细内容。

你需要输出严格的 JSON 格式，不要包含任何其他文字。

你可以使用的页面类型（page_type 必须使用以下精确值）：
{page_type_list}

每种 page_type 的 body 数量要求：
{body_rules}

输出格式要求：
{{
  "title": "PPT 总标题",
  "subtitle": "副标题",
  "author": "作者",
  "date": "日期",
  "slides": [
    {{
      "page_type": "cover",
      "title": "标题"
    }},
    {{
      "page_type": "toc",
      "items": ["第一章 标题", "第二章 标题", ...]
    }},
    {{
      "page_type": "具体的page_type值",
      "title": "页面标题",
      "body": ["要点1", "要点2", ...],
      "labels": ["标签1", "标签2", ...],
      "subtitle": "副标题（如果该类型有副标题slot）"
    }},
    {{
      "page_type": "ending"
    }}
  ]
}}

规则：
1. 页数控制在 10-20 页
2. 每个要点不超过 40 个中文字符
3. 标题不超过 20 个中文字符
4. 正文不超过 5 个要点
5. 必须包含封面和结束页
6. 文字长度尽量接近字数上限的 80%-90%，不要写得太短。视觉上文本框填满 80%-90% 的效果最好。
   例如上限 100 字的内容，应该写到 80-90 字；上限 20 字的标题，应该写到 16-18 字。"""


class LLMClient:
    """Kimi K2.5 API 客户端"""

    def __init__(self, api_key=None, verbose=False):
        api_key = api_key or os.environ.get("MOONSHOT_API_KEY")
        if not api_key:
            raise ValueError("请设置 MOONSHOT_API_KEY 环境变量或传入 api_key 参数")

        self.verbose = verbose
        self.client = OpenAI(
            api_key=api_key,
            base_url="https://api.moonshot.cn/v1",
        )

    def check_connection(self):
        """检查 API Key 连通性"""
        try:
            resp = self.client.models.list()
            models = [m.id for m in resp.data]
            if "kimi-k2.5" in models:
                print("  API 连通正常，kimi-k2.5 模型可用")
                return True
            else:
                print(f"  API 连通，但未找到 kimi-k2.5，可用模型: {models}")
                return False
        except Exception as e:
            print(f"  API 连接失败: {e}")
            return False

    def _chat(self, messages, json_mode=False):
        """调用 Kimi K2.5 API"""
        kwargs = {
            "model": "kimi-k2.5",
            "messages": messages,
            "max_completion_tokens": 16384,
        }
        if json_mode:
            kwargs["response_format"] = {"type": "json_object"}

        if self.verbose:
            total_chars = sum(len(m.get("content", "")) for m in messages if isinstance(m.get("content"), str))
            print(f"  [LLM] 发送请求: {len(messages)} 条消息, 约 {total_chars} 字符...")

        try:
            response = self.client.chat.completions.create(**kwargs)
        except Exception as e:
            print(f"  [LLM] 请求失败: {e}")
            raise

        content = response.choices[0].message.content
        usage = response.usage
        finish_reason = response.choices[0].finish_reason

        if finish_reason == "length":
            print(f"  [警告] 输出被截断（达到 token 上限），尝试修复 JSON...")
            # 尝试补全截断的 JSON
            if content and not content.rstrip().endswith("}"):
                content = content.rstrip()
                # 找到最后一个完整的 } 并截断
                brace_count = 0
                for i in range(len(content) - 1, -1, -1):
                    if content[i] == '}':
                        brace_count += 1
                    elif content[i] == '{':
                        brace_count -= 1
                    if brace_count > 0:
                        content = content[:i+1]
                        # 补齐外层括号
                        while brace_count > 0:
                            content += '}'
                            brace_count -= 1
                        break

        if self.verbose:
            print(f"  [LLM] 收到响应: {usage.completion_tokens} tokens, 总计 {usage.total_tokens} tokens (finish: {finish_reason})")
        else:
            print(f"  [LLM 完成] 输入 {usage.prompt_tokens} tokens → 输出 {usage.completion_tokens} tokens (finish: {finish_reason})")

        return content

    def generate_outline(self, user_input, page_types=None):
        """
        根据用户输入生成 PPT 大纲。
        page_types: 从 page_types.json 加载的配置，用于告知 LLM 可用页面类型和字数限制。
        返回解析后的 JSON dict。
        """
        system_prompt = self._build_system_prompt(page_types)

        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": f"请根据以下内容生成 PPT 大纲：\n\n{user_input}"},
        ]
        result = self._chat(messages, json_mode=True)

        if not result or not result.strip():
            print("  [警告] LLM 返回为空，正在重试...")
            result = self._chat(messages, json_mode=True)

        try:
            return json.loads(result)
        except json.JSONDecodeError as e:
            print(f"  [错误] JSON 解析失败: {e}")
            if self.verbose:
                print(f"  [原始响应前 500 字]: {result[:500]}")
            # 重试一次
            print("  正在重试...")
            result = self._chat(messages, json_mode=True)
            return json.loads(result)

    def _build_system_prompt(self, page_types=None):
        """根据 page_types 动态构建 system prompt"""
        if not page_types:
            return SYSTEM_PROMPT_TEMPLATE.format(page_type_list="- cover, toc, ending", body_rules="")

        # 构建页面类型列表
        type_lines = []
        body_rules_lines = []
        for pt in page_types:
            desc = pt.get("description", "")
            type_lines.append(f"- {pt['page_type']}: {desc}")

            # 统计各 slot 的 body 数量和字数要求
            slots = pt.get("slots", {})
            body_slots = [s for s in slots if "正文" in slots[s].get("role", "") or "要点" in slots[s].get("role", "") or "body" in s.lower()]
            label_slots = [s for s in slots if "标签" in slots[s].get("role", "")]
            title_slots = [s for s in slots if "标题" in slots[s].get("role", "") and "副" not in slots[s].get("role", "") and "子" not in slots[s].get("role", "")]

            rule_parts = []
            if title_slots:
                mc = slots[title_slots[0]].get("max_chars", 20)
                rule_parts.append(f"title 字数 {int(mc*0.8)}-{int(mc*0.9)} 字")
            if body_slots:
                count = len(body_slots)
                mc_values = [slots[s].get("max_chars", 40) for s in body_slots]
                avg_min = int(sum(mc_values) / len(mc_values) * 0.8)
                avg_max = int(sum(mc_values) / len(mc_values) * 0.9)
                rule_parts.append(f"body 需要 {count} 条，每条 {avg_min}-{avg_max} 字")
            if label_slots:
                count = len(label_slots)
                rule_parts.append(f"labels 需要 {count} 条标签（每组小标题，各 {slots[label_slots[0]].get('max_chars', 8)} 字以内）")

            # 检查是否有 subtitle slot
            sub_slots = [s for s in slots if "副标题" in slots[s].get("role", "") or "引言" in slots[s].get("role", "")]
            if sub_slots:
                rule_parts.append("需要 subtitle 字段")

            if rule_parts:
                body_rules_lines.append(f"- {pt['page_type']}: " + "，".join(rule_parts))

        page_type_list = "\n".join(type_lines)
        body_rules = "\n".join(body_rules_lines)

        return SYSTEM_PROMPT_TEMPLATE.format(
            page_type_list=page_type_list,
            body_rules=body_rules,
        )

    def refine_outline(self, current_outline, user_feedback, page_types=None):
        """
        根据用户反馈修改大纲。
        """
        system_prompt = self._build_system_prompt(page_types)
        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": f"请根据以下内容生成 PPT 大纲：\n\n（初始输入）"},
            {"role": "assistant", "content": json.dumps(current_outline, ensure_ascii=False)},
            {"role": "user", "content": f"请根据以下反馈修改大纲：\n\n{user_feedback}"},
        ]
        result = self._chat(messages, json_mode=True)
        return json.loads(result)

    def expand_content(self, outline):
        """
        将大纲展开为更详细的内容，包含每页的完整文字。
        """
        expand_prompt = """你是一个 PPT 内容撰写专家。请将以下大纲展开为详细的 PPT 内容。

对于每一页，你需要提供：
1. 页面的完整标题
2. 正文内容（列表形式，每个要点 20-40 字）
3. 如果是引言页，提供完整的引言文字

保持专业性和逻辑性。正文要简洁有力，适合演示场景。

输出严格的 JSON 格式，结构与输入相同，但 body 内容要更详细充实。"""

        messages = [
            {"role": "system", "content": expand_prompt},
            {"role": "user", "content": json.dumps(outline, ensure_ascii=False)},
        ]
        result = self._chat(messages, json_mode=True)
        return json.loads(result)

    def select_layouts(self, outline, available_pages):
        """
        根据内容大纲和可用模板页，为每页选择最合适的模板页。

        available_pages: [
            {"index": 1, "page_type": "cover", "description": "紫色封面"},
            ...
        ]
        """
        layout_prompt = f"""你是一个 PPT 版式设计专家。

你需要为每一页内容选择最合适的模板页面。

可用的模板页面：
{json.dumps(available_pages, ensure_ascii=False, indent=2)}

规则：
1. cover 只能用封面模板
2. toc 只能用目录模板
3. content/two_column/three_cards 用对应类型的内容模板
4. ending 用结束页模板
5. 优先选择元素数量和类型最匹配的模板页

输出 JSON 格式：
{{
  "assignments": [
    {{
      "slide_index": 0,
      "template_page_index": 1,
      "reason": "选择原因"
    }}
  ]
}}"""

        messages = [
            {"role": "system", "content": layout_prompt},
            {"role": "user", "content": json.dumps(outline, ensure_ascii=False)},
        ]
        result = self._chat(messages, json_mode=True)
        return json.loads(result)

    def generate_slot_bindings(self, slide_content, template_elements):
        """
        将内容绑定到模板页的 slot 上。

        template_elements: 该页面的元素列表（来自 schema.json）
        """
        binding_prompt = f"""你是一个 PPT 内容填充专家。

这是模板页面的元素信息（按 z_index 排序）：
{json.dumps(template_elements, ensure_ascii=False, indent=2)}

这是需要填入的内容：
{json.dumps(slide_content, ensure_ascii=False, indent=2)}

请将内容分配到对应的元素中。规则：
1. 标题内容放入标题类元素（名称含"标题"的）
2. 正文内容放入矩形文本框（名称含"矩形"的）
3. 不要修改装饰性元素（无文本的形状、图片背景等）
4. 注意文本长度要适合元素大小

输出 JSON 格式：
{{
  "replacements": {{
    "元素名称": "要填入的文本"
  }}
}}"""

        messages = [
            {"role": "system", "content": binding_prompt},
            {"role": "user", "content": "请生成绑定关系"},
        ]
        result = self._chat(messages, json_mode=True)
        return json.loads(result)
