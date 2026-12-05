-- SIMULATED DATA: schema for a portfolio project, not real customer records.
PRAGMA foreign_keys = ON;

-- One row per survey respondent
CREATE TABLE survey_responses (
    respondent_id       TEXT PRIMARY KEY,
    survey_date         TEXT NOT NULL,
    platform            TEXT NOT NULL,
    city                TEXT,
    state               TEXT,
    city_tier           TEXT,
    age                 INTEGER,
    age_group           TEXT,
    gender              TEXT,
    occupation          TEXT,
    income_band         TEXT,
    tenure_months       INTEGER,
    tenure_band         TEXT,
    orders_per_month    INTEGER,
    usage_band          TEXT,
    primary_use_case    TEXT,
    avg_order_value_inr INTEGER,
    price_sensitivity   TEXT,
    nps_score           INTEGER NOT NULL CHECK (nps_score BETWEEN 0 AND 10),
    nps_category        TEXT NOT NULL CHECK (nps_category IN ('Promoter', 'Passive', 'Detractor')),
    comment             TEXT,
    has_comment         INTEGER NOT NULL CHECK (has_comment IN (0, 1)),
    sentiment           TEXT,
    sentiment_score     INTEGER
);

-- One row per respondent per journey touchpoint
CREATE TABLE journey_ratings (
    respondent_id TEXT NOT NULL REFERENCES survey_responses (respondent_id),
    touchpoint    TEXT NOT NULL,
    touchpoint_id INTEGER NOT NULL,          -- journey order, 1 to 7
    rating        INTEGER CHECK (rating BETWEEN 1 AND 5),
    PRIMARY KEY (respondent_id, touchpoint)
);

-- One row per comment sentence that matched a theme
CREATE TABLE feedback_themes (
    respondent_id TEXT NOT NULL REFERENCES survey_responses (respondent_id),
    sentence_no   INTEGER NOT NULL,          -- position in the comment, starting at 1
    sentence      TEXT NOT NULL,
    theme         TEXT NOT NULL,
    tone          TEXT NOT NULL CHECK (tone IN ('Complaint', 'Praise', 'Neutral')),
    PRIMARY KEY (respondent_id, sentence_no)
);

CREATE INDEX idx_responses_platform ON survey_responses (platform);
CREATE INDEX idx_responses_category ON survey_responses (nps_category);
CREATE INDEX idx_ratings_touchpoint ON journey_ratings (touchpoint);
CREATE INDEX idx_themes_theme_tone  ON feedback_themes (theme, tone);
