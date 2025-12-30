# RewindOS — Christmas Music Cost Hypothesis (Sitcoms)

This mini RewindOS project explores whether licensed Christmas music appears less frequently in modern sitcom Christmas episodes, potentially suggesting cost/licensing constraints.

## Dataset
`data/rewindOS_christmas_sitcom_music.xlsx`

Columns include:
- Show Title
- Episode (SxxExx)
- Episode Name
- Songs Used
- Song Count
- Classic vs Modern
- Public Domain vs Licensed
- Diegetic (Yes/No)

## Run
```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# Mac/Linux:
source .venv/bin/activate

pip install -r requirements.txt
python src/plot_christmas_music_cost.py
