# CSV / Excel to interactive dashboard

![cover](assets/cover.png)

Turn any CSV or Excel file (sales, orders, leads, expenses, survey results, website or ad exports, inventory) into a single interactive HTML dashboard that opens offline in any browser - KPI tiles, a trend chart by day/week/month, top-10 breakdowns, live filters, click-to-filter bars, a searchable sortable table and a filtered-CSV download - plus a short written summary of what the data shows. Use when the user shares a spreadsheet and wants a dashboard, charts, a report, a quick analysis, or something to send to a client or boss; no Power BI, Tableau or internet needed.

An agent skill in the open **SKILL.md** format. It works with Claude Code, Codex CLI, Cursor, Gemini CLI, VS Code Copilot and other agents that load skills.

## Install

**Claude Code** (personal skills folder):

```bash
git clone https://github.com/HunainDanish/csv-to-dashboard.git ~/.claude/skills/csv-to-dashboard
```

Windows (PowerShell):

```powershell
git clone https://github.com/HunainDanish/csv-to-dashboard.git "$env:USERPROFILE\.claude\skills\csv-to-dashboard"
```

Other agents: copy this folder into the agent's skills directory. Then just ask your agent for the task; it loads the skill when it fits.

Also on the Agensi marketplace: https://www.agensi.io/creators/hunain-danish

## What's inside

- `SKILL.md` - the instructions your agent follows
- `scripts/dashboard.py` - profile a CSV/XLSX and build one offline interactive HTML dashboard

## Author

Hunain Danish - Full-stack & AI engineer. [LinkedIn](https://www.linkedin.com/in/hunaindanish) · [Portfolio](https://hunain-danish.vercel.app)

## License

MIT
