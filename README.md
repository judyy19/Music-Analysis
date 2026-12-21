# Eva — TME Music Revenue & Royalty Analysis

Tools for turning raw Tencent Music (TME) settlement spreadsheets into clean song,
album and monthly revenue reports, and for calculating royalty fees per right holder.

There are two parts:

| Part | What it is | Entry point |
|---|---|---|
| [analysis/](analysis/) | The working pipeline: ETL, cleaning, reports, charts, royalty calc, local dashboard | [Forward.ipynb](analysis/Forward.ipynb), [generate_report_Forward.py](analysis/generate_report_Forward.py) |
| [royalty-system-prototype/](royalty-system-prototype/) | A self-contained Streamlit portal of the same logic, deployable to GCP Cloud Run | [app.py](royalty-system-prototype/app.py) |

## Repository layout

```
analysis/
  config.py                  # paths, column schema, platform map, artist/song alias maps
  pipeline.py                # ETL: read Excel → map columns → compute clicks → clean → SQLite cache
  utils.py                   # column matching, UPC cleaning
  reporting.py               # song / album / monthly reports + Excel styling
  plotting.py                # matplotlib/seaborn charts
  generate_report_Forward.py # one-shot script: monthly song report
  calculate_royalty.py       # royalty fee report for one right holder
  dashboard.py               # local Streamlit royalty dashboard
  Forward.ipynb              # main exploratory notebook (checks, exclusions, charts, exports)
  tool script/               # one-off helpers (file lists, bill revenue check, missing ISRC, merges)
input/                       # raw source files (not committed except zips listed in git)
  TME/                       # Forward source files (current BASE_PATH)
  sony_TME/, sony_網易/      # earlier Sony projects (大曲庫, 半陽, 喜歡)
  Royalty_Fee_Rate.xlsx      # ISRC → right_holder → percentage
output/
  FORWARD/                   # Forward reports and charts
  Sony/, Sony_Final/         # Sony project deliverables
  Royalty/                   # <right_holder>_Royalty_Report.xlsx
  tme_cache.db               # SQLite cache of parsed raw rows
royalty-system-prototype/    # Cloud Run portal (see below)
test/                        # sample input file for quick runs
```

`.xlsx`, `.csv`, `.zip`, `.rar` and `.db` files are git-ignored — the data lives
only on disk / the shared drive, not in the repo.

## Setup

Python 3.10+.

```bash
pip install pandas openpyxl matplotlib seaborn streamlit
```

Charts use the `Arial Unicode MS` font (set in `PLOT_STYLE` in
[config.py](analysis/config.py)) so Chinese labels render on macOS.

> **Paths:** [config.py](analysis/config.py) uses an absolute `BASE_PATH` and output
> paths relative to `analysis/`. Run scripts and the notebook from inside
> `analysis/` (the report script `chdir`s there itself), and update `BASE_PATH`
> if the repo lives somewhere else.

## Typical workflow

1. **Add new raw files** under `input/TME/` (unzip archives first). Files whose
   names start with anything in `EXCLUDE_FILE_NAME` (`bill`, `~$`, `保底金明细`,
   `数专`, `音乐汇总单`, `合同收入`, `digital_album`) are skipped.
2. **Set the project** in [config.py](analysis/config.py): `company`, `BASE_PATH`
   and output paths. Commented-out blocks show the Sony settings.
3. **Run the analysis** — either:
   - open [Forward.ipynb](analysis/Forward.ipynb) and run top to bottom (checks for
     non-HK / TW songs, missing UPC, synthetic ISRCs, name discrepancies; then
     trend, top-song, platform and album charts; then exports), or
   - for just the monthly song report:
     ```bash
     python analysis/generate_report_Forward.py
     ```
     Edit `START_MONTH` / `END_MONTH` at the top of the script.
4. **Calculate royalties** — set `RIGHT_HOLDER`, `START_MONTH`, `END_MONTH` in
   [calculate_royalty.py](analysis/calculate_royalty.py), then:
   ```bash
   cd analysis && python calculate_royalty.py
   ```
   Output: `output/Royalty/<RIGHT_HOLDER>_Royalty_Report.xlsx`.
5. **Or use the dashboard** to pick a right holder and period interactively and
   download the report:
   ```bash
   cd analysis && streamlit run dashboard.py
   ```

The first run parses every Excel file into `output/tme_cache.db`. Later runs only
re-read new or modified files and drop rows for deleted files. Delete the `.db`
to force a full rebuild (e.g. after changing `STANDARD_SCHEMA`).

## How the data is processed

**Column mapping.** Source files come in Chinese and English variants with
different headers. `STANDARD_SCHEMA` in [config.py](analysis/config.py) maps every
known header alias to a standard column (`Date`, `ISRC`, `Song`, `Artist`,
`Revenue`, `Platform`, `Album`, `UPC`, plus click columns). To support a new
header, add it to the alias list.

**Clicks.** The file-name prefix decides which columns are summed into
`Total_Clicks` ([pipeline.py](analysis/pipeline.py) `calculate_clicks`):

| Prefix | Summed columns |
|---|---|
| `aiting` / `爱听` | `Aiting_Free`, `Aiting_Sub` |
| `k_` / `k歌` | `K_Lyrics`, `K_Comp`, `K_Rec_Orig`, `K_Rec_Kara_Lic`, `K_Rec_Kara_TME` |
| `single` / `单曲` | `Single_IOS`, `Single_Others` |
| `song` / `歌曲` | `Song_Free_Normal`, `Song_Free_NonNormal`, `Song_Sub_Basic`, `Song_Sub_Senior`, `Song_MuCoin` |
| `mv` | `MV_Comp` |
| anything else | 0 |

**Cleaning** (`clean_and_unify_data`):
- Dates → `YearMonth` (`2024-09`).
- Platform names unified via `PLATFORM_MAP` (e.g. `QQ音乐` → `QQMusic`).
- Artist names normalised via `ARTIST_ALIAS_MAP`; order of multiple artists
  doesn't matter. Song names normalised via `SONG_ALIAS_MAP`. The current alias
  rules are also documented in `output/FORWARD/別名清理規則.txt`.
- Missing ISRC is filled with a synthetic `SONG - ARTIST` key (uppercase, no spaces).
- ISRCs are uppercased.

**Exclusions for Forward reports** (applied in the notebook / report script):
- ISRC starting with `TW` (Taiwan songs).
- Rows with empty UPC (exported separately as `missing_UPC`).
- Synthetic ISRCs (containing `-`) — excluded from calculations since the 8/21 update.
- Manual fix: `我和你 - 仙杜拉` → ISRC `HKG631874004`.

Top-N rankings group by ISRC only, so the same song on different albums is summed
into one row.

**Verifying numbers.** Spot-check a few songs' revenue and clicks against the
`bill_*` summary files (TME) or the 總計表 sheet (NetEase).
[tool script/check revenue.py](analysis/tool%20script/check%20revenue.py) builds a
revenue summary from the `bill_` files.

## Royalty rate file

`input/Royalty_Fee_Rate.xlsx` needs at least these columns:

| Column | Meaning |
|---|---|
| `ISRC` | Song ISRC |
| `right_holder` | Name used for `RIGHT_HOLDER` / the dashboard filter |
| `percentage` | Share as a fraction (e.g. `0.3`) |

Royalty fee = monthly revenue × percentage, summed over the chosen period.

## Royalty system prototype

A standalone version with its own config, SQLite DB, error reporting and a
Streamlit portal.

```bash
cd royalty-system-prototype
pip install -r requirements.txt
python app.py --init         # create tables, load Royalty_Fee_Rate.xlsx, seed admin user
python app.py --etl          # ingest raw files into SQLite
python app.py --run-portal   # launch the Streamlit portal
```

Paths can be overridden with the environment variables `DATABASE_PATH`,
`INPUT_DIR`, `RATE_FILE_PATH` and `OUTPUT_DIR`. By default it looks for
`../input/TME`, `../input/Royalty_Fee_Rate.xlsx` and `../output/Royalty`.

The default admin login is set in
[royalty-system-prototype/config.py](royalty-system-prototype/config.py) — change it
before deploying anywhere shared.

**Deploying to Cloud Run:** with Docker Desktop running and `gcloud` authenticated,
run `./deploy.sh`. It builds an amd64 image, pushes it to GCR and deploys the
`royalty-app` service in `asia-east1`.

> The prototype keeps its own copy of the schema and alias maps. When you change
> `ARTIST_ALIAS_MAP`, `SONG_ALIAS_MAP` or `STANDARD_SCHEMA` in
> `analysis/config.py`, update `royalty-system-prototype/config.py` too — they
> have already drifted (e.g. the latest artist/song aliases are missing there).
