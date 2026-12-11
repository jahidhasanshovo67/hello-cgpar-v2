# Hello CGPAR v2 — Sohoj Version

v1 er letter bananor ongsho (DOCX/PDF, template, formatting) ekdom same ache — shudhu bebohar ta onek easy kora hoyeche, ar Excel e hate entry dewar kaj ta ar lagbe na.

## Ki bodleche (v1 er sathe tulona)

- **2 ta tab shudhu:** `Letter Banano` ar `Record / Dashboard`. v1 e 5 ta section chilo.
- **Letter banano 3 step e:** (1) Student ID dao, (2) Company beche nao, (3) Generate chap dao. Official, date, start month, designation, email — sob default thik thake, dorkar hole Settings theke bodlano jay.
- **Student ID dile nam/gender auto-fill hoy** (SBE list theke). Non-SBE hole nam manually likhte hoy, ageo tai chilo.
- **Auto Excel log — sobcheye boro change:** Generate korlei proti company er jonno ekta kore row `letters_log.json` e auto save hoy. Ar hate Excel e bosate hobe na. Dashboard theke jekono somoy **Download Updated Excel** chap dile ager format er motoi Excel pawa jabe — school+semester wise sheet, date wise group, Total row, ar Summary sheet.
- **Notun company asolei save hoy:** v1 er SETUP doc e lekha chilo notun company GitHub e save hobe, kintu v1 er code e seta chilo na — company shudhu oi session e thakto, restart hole hariye jeto. v2 te token thakle GitHub e permanently save hoy, na thakle session-only bole dey, ar crash kore na.
- **Dashboard:** mot letter, ajke, ei mashe, ei semester e koto — ar ID/nam/company diye khujo, school/semester diye filter koro, purono letter abar Word/PDF download koro.
- **Duplicate code komano hoyeche:** v1 e `_register_pdf_fonts()` duibar lekha chilo, ekhon ekbar.

## Deploy kivabe (kono extra setup lagbe na)

1. GitHub repo te giye `app.py` replace koro, ar notun file gula add koro: `logbook.py`, `letters_log.json`, `requirements.txt` (ekhane `openpyxl` add kora hoyeche).
2. Baki file gula same thakbe: `students.json`, `companies.json`, `template_director.docx`, `template_deputy.docx`, `packages.txt`, `fonts/` folder.
3. Commit koro. Streamlit Community Cloud nijei rebuild korbe. Entrypoint ager motoi `app.py`.

Bas, ei tukui. Token charai cholbe.

## Permanent save chaile (optional, pore korleo hobe)

1. GitHub e fine-grained token banao (Contents: Read and write, shudhu ei repo er jonno) — details `SETUP_ADD_NEW_COMPANY.md` e ache.
2. Streamlit Cloud → App Settings → Secrets e bosao:

```toml
GITHUB_TOKEN = "github_pat_..."
GITHUB_REPO = "tomar-username/tomar-repo"
GITHUB_BRANCH = "main"
```

Token thakle prottek letter ar notun company GitHub e save hobe, app e green tick dekhabe. Token na thakle app holud warning dekhabe: "Log shudhu ei session e ache — Updated Excel download kore rakho."

## Doinondin bebohar — 3 step

1. **Letter Banano tab:** Student ID likho → nam auto asbe → School/Major check koro → Company khujo, address auto asbe (chaile edit koro).
2. **Generate chap dao:** Word ar PDF download hobe, ar log e row auto joma hobe.
3. **Record / Dashboard tab:** chaile Updated Excel download koro, ba ID diye khuje purono letter abar download koro.

## Semester kivabe ber hoy

Letter date theke auto: Jan–Apr = Spring, May–Aug = Summer, Sep–Dec = Autumn. Sheet er nam hoy jemon `SBE Autumn 2026`, `SETS Autumn 2026`, `Others Autumn 2026` (SELS/SLASS/SPPH Others e jay). SL (serial) oi sheet e auto bare.

## File gula

- `app.py` — Streamlit app (v2 UI + v1 er letter engine)
- `logbook.py` — log, semester/SL, ar Excel bananor logic (Streamlit chara test kora jay)
- `letters_log.json` — ekhon porjonto 4 ta asol letter ache (Dec 10, 2026): Farjana Afrin Nahin — Dhaka Bank; Sharuk Hasan — MTB ar Dhaka Bank; Jishan Ahmed — Wohab Ideal Public School
- `students.json`, `companies.json` — v1 er motoi
- `requirements.txt` — ekhane `openpyxl` add kora hoyeche
