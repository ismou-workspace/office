CREATE TABLE `app_keys` (
	`kid` text PRIMARY KEY NOT NULL,
	`private_jwk` text NOT NULL,
	`created_at` integer NOT NULL
);
--> statement-breakpoint
CREATE TABLE `app_sessions` (
	`token_hash` text PRIMARY KEY NOT NULL,
	`account_id` text NOT NULL,
	`account_email` text NOT NULL,
	`account_name` text NOT NULL,
	`account_avatar` text NOT NULL,
	`account_locale` text DEFAULT 'en' NOT NULL,
	`compact_rows` integer DEFAULT false NOT NULL,
	`reduced_motion` integer DEFAULT false NOT NULL,
	`notification_level` text DEFAULT 'important' NOT NULL,
	`administrator` integer DEFAULT false NOT NULL,
	`permissions` text NOT NULL,
	`id_token` text NOT NULL,
	`sid` text NOT NULL,
	`access_token` text NOT NULL,
	`refresh_token` text,
	`access_token_expires_at` integer NOT NULL,
	`expires_at` integer NOT NULL,
	`created_at` integer NOT NULL
);
--> statement-breakpoint
CREATE INDEX `app_sessions_expires_at_index` ON `app_sessions` (`expires_at`);--> statement-breakpoint
CREATE INDEX `app_sessions_sid_index` ON `app_sessions` (`sid`);--> statement-breakpoint
CREATE TABLE `app_sign_in_attempts` (
	`state` text PRIMARY KEY NOT NULL,
	`code_verifier` text NOT NULL,
	`return_path` text NOT NULL,
	`expires_at` integer NOT NULL
);
--> statement-breakpoint
CREATE TABLE `document_server_settings` (
	`id` text PRIMARY KEY NOT NULL,
	`url` text NOT NULL,
	`internal_url` text,
	`callback_url` text,
	`secret` text NOT NULL,
	`updated_by` text NOT NULL,
	`updated_at` integer NOT NULL
);
--> statement-breakpoint
CREATE TABLE `office_sessions` (
	`id` text PRIMARY KEY NOT NULL,
	`entity_type` text NOT NULL,
	`provider_id` text NOT NULL,
	`owner_id` text NOT NULL,
	`entity_id` text NOT NULL,
	`via` text,
	`account_id` text,
	`mode` text NOT NULL,
	`file_name` text NOT NULL,
	`file_type` text NOT NULL,
	`document_key` text NOT NULL,
	`grant_token` text NOT NULL,
	`grant_expires_at` integer NOT NULL,
	`closed_at` integer,
	`created_at` integer NOT NULL
);
--> statement-breakpoint
CREATE INDEX `office_sessions_entity_idx` ON `office_sessions` (`entity_type`,`provider_id`,`owner_id`,`entity_id`);--> statement-breakpoint
CREATE INDEX `office_sessions_document_key_idx` ON `office_sessions` (`document_key`);