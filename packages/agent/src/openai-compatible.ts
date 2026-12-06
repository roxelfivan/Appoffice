export type ChatMessage = {
  role: "system" | "user" | "assistant" | "tool";
  content: string | null;
  tool_call_id?: string;
  tool_calls?: ToolCall[];
};

export type ToolCall = {
  id: string;
  type: "function";
  function: { name: string; arguments: string };
};

export type ChatTool = {
  type: "function";
  function: {
    name: string;
    description: string;
    parameters: Record<string, unknown>;
  };
};

export type ChatCompletionResponse = {
  choices: Array<{
    message: ChatMessage;
    finish_reason?: string | null;
  }>;
};

export async function chatCompletions(options: {
  endpoint: string;
  apiKey: string;
  model: string;
  messages: ChatMessage[];
  tools?: ChatTool[];
  temperature?: number;
  maxTokens?: number;
}): Promise<ChatCompletionResponse> {
  const base = options.endpoint.replace(/\/$/, "");
  const url = `${base}/chat/completions`;
  const response = await fetch(url, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${options.apiKey}`,
    },
    body: JSON.stringify({
      model: options.model,
      messages: options.messages,
      tools: options.tools,
      temperature: options.temperature ?? 0.4,
      max_tokens: options.maxTokens ?? 8192,
    }),
  });

  if (!response.ok) {
    const text = await response.text();
    throw new Error(`Provider error ${response.status}: ${text.slice(0, 500)}`);
  }

  return (await response.json()) as ChatCompletionResponse;
}
