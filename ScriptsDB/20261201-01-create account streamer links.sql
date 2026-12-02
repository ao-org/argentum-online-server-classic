CREATE TABLE IF NOT EXISTS "account_streamer_link" (
    "account_id" INTEGER NOT NULL,
    "platform" INTEGER NOT NULL CHECK ("platform" IN (1, 2)),
    "channel_name" VARCHAR(25) NOT NULL,
    "verification_code" VARCHAR(15) NOT NULL,
    "requester_name" VARCHAR(30) NOT NULL,
    "requested_at" INTEGER NOT NULL,
    "is_verified" INTEGER NOT NULL DEFAULT 0 CHECK ("is_verified" IN (0, 1)),
    PRIMARY KEY ("account_id", "platform"),
    CONSTRAINT "fk_account_streamer_link_account" FOREIGN KEY ("account_id") REFERENCES "account" ("id") ON DELETE CASCADE ON UPDATE CASCADE
);

CREATE UNIQUE INDEX IF NOT EXISTS "idx_account_streamer_link_channel"
    ON "account_streamer_link" ("platform", "channel_name" COLLATE NOCASE);

CREATE INDEX IF NOT EXISTS "idx_account_streamer_link_pending"
    ON "account_streamer_link" ("is_verified", "requested_at");
