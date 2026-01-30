# Continuous Evals Foundry

A collection of Python scripts for working with Azure AI Foundry evaluations and Microsoft 365 Copilot Chat API.

## Prerequisites

### Installation

Install the required dependencies:

```bash
pip install -r requirements.txt
```

Or install packages individually:

```bash
pip install azure-ai-projects azure-identity azure-monitor-query azure-ai-evaluation pandas python-dotenv
```

### Environment Variables

Create a `.env` file in the root directory with the following variables:

```env
# Azure AI Foundry Configuration
AZURE_AI_PROJECT_ENDPOINT="<your-azure-ai-project-endpoint>"
AZURE_AI_AGENT_NAME="<your-agent-name>"
AZURE_AI_MODEL_DEPLOYMENT_NAME="<your-model-deployment-name>"

# Azure OpenAI Configuration
AZURE_OPENAI_ENDPOINT="<your-azure-openai-endpoint>"
AZURE_OPENAI_DEPLOYMENT="<your-deployment-name>"

# Microsoft 365 Copilot Chat Configuration (for test-chat-copilot.py only)
AZURE_CLIENT_ID="<your-app-registration-client-id>"
AZURE_TENANT_ID="<your-tenant-id>"
AZURE_REDIRECT_URI="http://localhost:8400"
```

---

## Scripts

### 1. continous-evals.py

**Description:** Demonstrates how to create and manage continuous evaluation rules using the Azure AI Project Client for V2 of Foundry! This script creates an AI agent, sets up continuous evaluation with violence detection and task adherence evaluators, and runs an interactive chat session.

**Prerequisites:**
- Azure AI Foundry project with proper IAM configuration
- Assign your AI Foundry project managed identity the "Azure AI User" role:
  1. Open [Azure Portal](https://portal.azure.com)
  2. Search for the AI Foundry project from the search bar
  3. Navigate to **Access control (IAM)** → **Add**
  4. In **Add role assignment**, search for "Azure AI User"
  5. Choose "User, group, or service principal" or "Managed Identity"
  6. Add your AI Foundry project managed identity

**Required Environment Variables:**
- `AZURE_AI_PROJECT_ENDPOINT`
- `AZURE_AI_AGENT_NAME`
- `AZURE_AI_MODEL_DEPLOYMENT_NAME`
- `AZURE_OPENAI_ENDPOINT`

**Usage:**

```bash
python continous-evals.py
```

**What it does:**
1. Creates an AI agent with a prompt definition
2. Sets up continuous evaluation with:
   - Violence detection evaluator
   - Task adherence evaluator
3. Creates an evaluation rule that triggers on agent response completions
4. Starts an interactive chat session where you can ask questions
5. Automatically runs evaluations after each response
6. Provides a URL to view evaluation results in the browser

**Interactive Commands:**
- Type your question and press Enter to chat with the agent
- Type `quit` or `exit` to end the session

---

### 2. evalsv2-arian.py

**Description:** Similar to `continous-evals.py`, this script demonstrates continuous evaluation rule management with the Azure AI Project Client. It follows the same pattern of creating an agent, setting up evaluations, and running an interactive session.

**Prerequisites:**
Same as `continous-evals.py` - requires Azure AI Foundry project with proper IAM configuration.

**Required Environment Variables:**
- `AZURE_AI_PROJECT_ENDPOINT`
- `AZURE_AI_AGENT_NAME`
- `AZURE_AI_MODEL_DEPLOYMENT_NAME`
- `AZURE_OPENAI_ENDPOINT`

**Usage:**

```bash
python evalsv2-arian.py
```

**What it does:**
1. Creates an AI agent with a prompt definition
2. Configures continuous evaluation with violence detection and task adherence evaluators
3. Creates an evaluation rule triggered by response completions
4. Starts an interactive chat session
5. Runs evaluations after each response and displays results

---

### 3. test-chat-copilot.py

**Description:** Demonstrates how to interact with the Microsoft 365 Copilot Chat API (Beta) using Microsoft Graph. This script acquires a user token via interactive browser authentication and sends queries to Copilot Chat.

**Prerequisites:**

1. **Azure App Registration** with the following delegated permissions (admin consent required):
   - `Sites.Read.All`
   - `Mail.Read`
   - `People.Read.All`
   - `OnlineMeetingTranscript.Read.All`
   - `Chat.Read`
   - `ChannelMessage.Read.All`
   - `ExternalItem.Read.All`

2. **Enable Public Client Flow** in your App Registration:
   1. Go to Azure Portal → App Registrations → Your App
   2. Navigate to **Authentication**
   3. Scroll to **Advanced settings** → **Allow public client flows**
   4. Toggle to **Yes** and click Save

3. **Configure Redirect URI:**
   - Add `http://localhost:8400` (or your preferred localhost port) as a Mobile and Desktop application redirect URI

**Required Environment Variables:**
- `AZURE_CLIENT_ID` - Your App Registration Client ID
- `AZURE_TENANT_ID` - Your Azure AD Tenant ID
- `AZURE_REDIRECT_URI` - Redirect URI (default: `http://localhost`)

**Usage:**

```bash
python test-chat-copilot.py
```

**What it does:**
1. Acquires a Microsoft Graph API token via interactive browser login
2. Creates a new Copilot conversation
3. Sends a query to Microsoft 365 Copilot ("What is the status of my inbox?")
4. Parses and displays the Copilot response including any citations

**Note:** This API is in BETA and subject to change.

---

## Authentication

All scripts use `DefaultAzureCredential` or `InteractiveBrowserCredential` from the `azure-identity` package. Ensure you are logged in to Azure:

```bash
az login
```

Or set up appropriate authentication credentials for your environment.

---

## References

- [Azure AI Foundry Agent Evaluators Documentation](https://learn.microsoft.com/en-us/azure/ai-foundry/concepts/evaluation-evaluators/agent-evaluators)
- [OpenAI API Reference](https://platform.openai.com/docs/api-reference)
- [Microsoft Graph Copilot API (Beta)](https://learn.microsoft.com/en-us/graph/api/resources/copilot-api-overview)
