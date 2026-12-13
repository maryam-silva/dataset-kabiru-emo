# KABIRU-Emo: Academic Emotion Classification

Fine-tuning IndoBERT and XLM-R to classify academic emotions in Indonesian student messages across seven categories: `curiosity`, `confusion`, `frustration`, `enjoyment`, `boredom`, `anxiety`, `neutral`.

## Dataset

**[KABIRU-Emo on Kaggle](https://www.kaggle.com/datasets/maryamsilvaa/kabiru-emo)**

- **3,098 messages** from 241 undergraduate students (Indonesia)
- Students typed a message to an AI assistant in response to 14 learning vignettes, each designed to evoke a specific academic emotion
- Each student selected their own emotion label while typing (**self-labeling**)
- Validated by an independent counselor on a 210-text subset (Cohen's kappa = 0.81)
- Split by respondent (no data leakage): train 2,487 / val 310 / test 301

**Label distribution (full dataset):**

| Label | Count |
|---|---|
| neutral | 919 |
| curiosity | 460 |
| anxiety | 424 |
| enjoyment | 419 |
| confusion | 405 |
| frustration | 353 |
| boredom | 318 |

## Results

| Model | Test macro-F1 |
|---|---|
| IndoBERT-base (`indobert-base-p2`) | 0.656 |
| IndoBERT-large (`indobert-large-p1`) | 0.676 |
| XLM-R (`xlm-roberta-base`) | 0.568 |

Macro-F1 on the 301-text test split, averaged over three seeds.

Training: dropout 0.2, label smoothing 0.1, weight decay 0.05, class weights, warmup 10%, batch 16, 3 seeds.

## Repository Structure

```
project-kabiru/
├── notebooks/        Colab notebooks for training and evaluation
│   ├── indobert_training.ipynb
│   ├── indobert_tuning.ipynb
│   ├── model_evaluation.ipynb
│   ├── model_comparison.ipynb
│   ├── xlmr_training.ipynb
│   └── learning_curve.ipynb
├── src/              Data preparation and annotation scripts
├── data/             Raw responses and splits (not tracked by git)
├── models/           Saved model checkpoints (not tracked by git)
└── logs/             Training logs (not tracked by git)
```

## Setup

```bash
pip install -r requirements.txt
```

API keys go in `.env` (not tracked by git).

## Data Splits

```bash
python src/split_data.py --aturan self    # use respondent self-labels
```

Split is done by respondent so no respondent appears in more than one split.
Train: 2,487 / Val: 310 / Test: 301.

## LLM Annotation

Gemini (`gemini-2.0-flash`) was used as a consistency check (Cohen's kappa with respondents = 0.60).
It is not used as the ground-truth label; self-labels are.

```bash
python src/trial_annotation_llm.py --cek         # dry run
python src/trial_annotation_llm.py               # run annotation
```

## License

Code: MIT. Dataset: CC BY 4.0 (see Kaggle).
