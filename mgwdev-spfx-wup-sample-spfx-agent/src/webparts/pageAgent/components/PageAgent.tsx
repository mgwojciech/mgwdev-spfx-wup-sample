import * as React from 'react';
import styles from './PageAgent.module.scss';
import type { IPageAgentProps } from './IPageAgentProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { GraphPersona, useGraph } from 'mgwdev-m365-components';
import { Button, Input } from '@fluentui/react-components';
import { SendRegular } from '@fluentui/react-icons';

declare global {
  interface Window {
    __WUP: {
      actions: Record<string, {
        description: string;
        input: Record<string, any>;
        run: (input: Record<string, any>) => Promise<any>;
      }>
    }
  }
}

export default function PageAgent() {
  const { graphClient } = useGraph();
  const [prompt, setPrompt] = React.useState('');
  const [conversationId, setConversationId] = React.useState<string | null>(null);

  const initConversation = async () => {
    const response = await graphClient.post("/copilot/conversations", {
      headers: {
        "Content-Type": "application/json",
        Accept: "application/json",
      },
      body: JSON.stringify({}),
    });
    const data = await response.json();
    if (!data.id) {
      throw new Error(data.error || "Failed to initialize conversation");
    }
    setConversationId(data.id);
  }

  React.useEffect(() => {
    initConversation().finally(() => {

    });
  }, [])

  return <div>
    <Input contentAfter={<Button appearance="transparent" disabled={!conversationId} icon={<SendRegular />} onClick={() => {
      //get actions from web ui protocol
      const actions = window.__WUP?.actions || {};
      //prepare metaprompt for agent
      const metaPrompt = `You are a helpful assistant embedded in a webpage. You have access to the following actions: ${Object.entries(actions).map(([name, action]) => `${name}: ${action.description}, arguments: ${JSON.stringify(action.input)}`).join('; ')}. When the user asks a question, determine if you can answer it directly or if you need to call one of the actions. If you need to call an action, respond with the action name and required input in JSON format. If you can answer directly, respond with the answer. DO NOT return any markup - just a json structure in format {action: string, arguments: any}. User question: ${prompt}`;

      graphClient.post(`/copilot/conversations/${conversationId}/chat`, {
        headers: {
          "Content-Type": "application/json",
          Accept: "application/json",
        },
        body: JSON.stringify({
          message: {
            text: metaPrompt
          },
          locationHint: {
            "timeZone": "America/New_York"
          }
        }),
      }).then(response => response.json())
        .then(data => {
          console.log("Agent response:", data);
          const agentMessage = data.messages?.[data.messages.length - 1];
          const messegeText = agentMessage?.text || '';
          console.log("Agent message text:", messegeText);
          const actionInfo = JSON.parse(messegeText);
          actions[actionInfo.action]?.run(actionInfo.arguments).then((result) => {
            console.log("Action result:", result);
            // Here you would send the result back to the agent if needed, or update the UI accordingly
          });
          // Here you would parse the agent's response and determine if it's an action call or a direct answer
        })
      //can You show me the news created in the last week only in Harmony Works site?
      console.log(metaPrompt);
    }} />} type="text" placeholder='Ask a question' value={prompt} onChange={(e) => setPrompt(e.target.value)} />
  </div>;
}
