English | [العربية](README.md)

# Taqni BI

Turns an Excel or CSV file into a Power BI report, and checks every number against the file. You don't need to know Power BI or write code.

![Report built by the agent from an Excel file, with sample data](docs/report-en.jpg)

*Built by the agent from an Excel file. The data is made up.*

## What it does
- **Checks your file:** finds repeated rows, empty cells and mixed dates, and asks you before changing anything that affects your numbers.
- **Builds the report:** the tables, the calculations and a page of charts, in English or Arabic.
- **Verifies the numbers:** calculates each one directly from your file and compares it with Power BI.
- **Explains and edits:** open a report you already have and ask about it, or ask for a new calculation.

## What you need
- A Windows PC.
- [Power BI Desktop](https://aka.ms/pbidesktopstore), free.
- [Claude for desktop](https://claude.com/download), signed in.

## Install
1. [Download Taqni-BI.mcpb](https://github.com/hhamoud211-spec/taqni-bi/raw/main/download/Taqni-BI.mcpb).
2. Open Claude and go to **Settings**, then **Extensions**. If you don't see it, go to **Desktop app** and click **Manage** next to Extensions.
3. Click **Advanced settings**, then **Install extension**, choose the file and click **Install**. You'll see a red warning that Anthropic hasn't verified the developer. Only install it if you trust where you downloaded it from.
4. Start a new chat and type: **Build a Power BI report from the sales file in my Downloads**.

The first time it opens Power BI, it asks you to accept [Microsoft's terms](https://github.com/microsoft/powerbi-modeling-mcp/blob/main/EULA.txt), then downloads Microsoft's free tool by itself.

## Your data
- Your Excel file stays on your PC, and the agent never changes it.
- Column names, summaries, results and some sample values are sent to Claude so it can understand the file.
- It tries to detect and hide phone numbers, emails, ID numbers and people's names. This isn't 100% guaranteed, so don't use it on confidential data without approval from your employer.
- Microsoft's tool may send Microsoft usage data.

## Limits of this first version
- One page per report, with up to 5 charts.
- `.xlsx` and `.csv` files only, up to 200 MB.
- Hijri dates are not supported.
- If you move the Excel file, the report needs its new path.

Built with Claude, and with Microsoft's [Power BI Authoring MCP server](https://github.com/microsoft/powerbi-modeling-mcp), which is downloaded from npm after you accept its terms. Independent project, not made or endorsed by Microsoft or Anthropic. MIT license.
