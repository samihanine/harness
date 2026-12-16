CREATE TABLE `analysis` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`title` text NOT NULL,
	`description` text,
	`owner_id` integer,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	`updated_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `analysis_column` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`analysis_id` integer NOT NULL,
	`table_id` integer NOT NULL,
	`name` text NOT NULL,
	`position` integer DEFAULT 0 NOT NULL,
	`kind` text DEFAULT 'group' NOT NULL,
	`expression` text NOT NULL,
	`format` text,
	`width` real,
	FOREIGN KEY (`analysis_id`) REFERENCES `analysis`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`table_id`) REFERENCES `analysis_table`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "analysis_column_kind" CHECK(kind IS NULL OR kind IN ('group', 'value'))
);
--> statement-breakpoint
CREATE INDEX `analysis_column_table` ON `analysis_column` (`table_id`);--> statement-breakpoint
CREATE TABLE `analysis_filter` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`analysis_id` integer NOT NULL,
	`table_id` integer NOT NULL,
	`field` text NOT NULL,
	`operator` text DEFAULT 'in' NOT NULL,
	`values` text,
	FOREIGN KEY (`analysis_id`) REFERENCES `analysis`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`table_id`) REFERENCES `analysis_table`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `analysis_filter_table` ON `analysis_filter` (`table_id`);--> statement-breakpoint
CREATE TABLE `analysis_format` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`analysis_id` integer NOT NULL,
	`table_id` integer NOT NULL,
	`column_name` text NOT NULL,
	`rule` text NOT NULL,
	`value1` text,
	`value2` text,
	`fill` text,
	`font_color` text,
	`bold` integer,
	FOREIGN KEY (`analysis_id`) REFERENCES `analysis`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`table_id`) REFERENCES `analysis_table`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "analysis_format_rule" CHECK(rule IS NULL OR rule IN ('greater', 'less', 'between', 'equal', 'text', 'color_scale', 'data_bar'))
);
--> statement-breakpoint
CREATE TABLE `analysis_state` (
	`conversation_id` text PRIMARY KEY NOT NULL,
	`analysis_id` integer,
	`table_id` integer,
	FOREIGN KEY (`conversation_id`) REFERENCES `conversation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`analysis_id`) REFERENCES `analysis`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`table_id`) REFERENCES `analysis_table`(`id`) ON UPDATE no action ON DELETE set null
);
--> statement-breakpoint
CREATE TABLE `analysis_table` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`analysis_id` integer NOT NULL,
	`source_id` integer,
	`name` text NOT NULL,
	`position` integer DEFAULT 0 NOT NULL,
	`description` text,
	`sort` text,
	`top` integer,
	`totals` integer DEFAULT true NOT NULL,
	`query` text,
	FOREIGN KEY (`analysis_id`) REFERENCES `analysis`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`source_id`) REFERENCES `source`(`id`) ON UPDATE no action ON DELETE set null
);
--> statement-breakpoint
CREATE INDEX `analysis_table_analysis` ON `analysis_table` (`analysis_id`);--> statement-breakpoint
CREATE TABLE `bookmark` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`name` text DEFAULT (lower(hex(randomblob(10)))),
	`display_name` text NOT NULL,
	`position` integer DEFAULT 0 NOT NULL,
	`group_name` text,
	`page_name` text,
	`hidden_visuals` text,
	`visuals` text,
	`apply_data` integer DEFAULT true NOT NULL,
	`apply_display` integer DEFAULT true NOT NULL,
	`apply_page` integer DEFAULT true NOT NULL,
	`raw` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `bookmark_report` ON `bookmark` (`report_id`);--> statement-breakpoint
CREATE TABLE `change` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`conversation_id` text,
	`batch` text NOT NULL,
	`table_name` text NOT NULL,
	`row_id` text NOT NULL,
	`op` text NOT NULL,
	`before` text,
	`after` text,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL
);
--> statement-breakpoint
CREATE INDEX `change_batch` ON `change` (`batch`);--> statement-breakpoint
CREATE INDEX `change_conversation` ON `change` (`conversation_id`);--> statement-breakpoint
CREATE TABLE `conversation` (
	`id` text PRIMARY KEY NOT NULL,
	`owner_id` integer,
	`screen` text NOT NULL,
	`item_kind` text,
	`item_id` text,
	`title` text NOT NULL,
	`rating` text,
	`comment` text,
	`view` text,
	`inspirations` text,
	`resources` text,
	`created` text,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	`updated_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `conversation_owner` ON `conversation` (`owner_id`);--> statement-breakpoint
CREATE TABLE `dataset` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`name` text NOT NULL,
	`description` text,
	`url` text,
	`pbi_id` text NOT NULL,
	`workspace_id` text,
	`app_id` text,
	`source` text,
	`warnings` text,
	`owner_id` integer,
	`public` integer DEFAULT true NOT NULL,
	`refreshed_at` text,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "dataset_source" CHECK(source IS NULL OR source IN ('tmdl', 'info'))
);
--> statement-breakpoint
CREATE INDEX `dataset_pbi` ON `dataset` (`pbi_id`);--> statement-breakpoint
CREATE TABLE `document` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`conversation_id` text,
	`owner_id` integer,
	`type` text,
	`name` text NOT NULL,
	`file_id` text NOT NULL,
	`size` integer,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`conversation_id`) REFERENCES `conversation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `filter` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`page_id` integer,
	`visual_id` integer,
	`name` text,
	`field` text NOT NULL,
	`operator` text DEFAULT 'in' NOT NULL,
	`values` text,
	`hidden` integer DEFAULT false NOT NULL,
	`locked` integer DEFAULT false NOT NULL,
	`single` integer,
	`raw` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`page_id`) REFERENCES `page`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`visual_id`) REFERENCES `visual`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `filter_report` ON `filter` (`report_id`);--> statement-breakpoint
CREATE TABLE `format_catalog` (
	`visual_type` text NOT NULL,
	`container` text NOT NULL,
	`object` text NOT NULL,
	`property` text NOT NULL,
	`value_type` text NOT NULL,
	PRIMARY KEY(`visual_type`, `object`, `property`)
);
--> statement-breakpoint
CREATE TABLE `hierarchy` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`dataset_id` integer NOT NULL,
	`table_id` integer NOT NULL,
	`table_name` text NOT NULL,
	`name` text NOT NULL,
	`levels` text,
	FOREIGN KEY (`dataset_id`) REFERENCES `dataset`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`table_id`) REFERENCES `model_table`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `layout` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`key` text NOT NULL,
	`name` text NOT NULL,
	`description` text,
	`look` text,
	`example` text,
	`background` text,
	`favorite` integer DEFAULT false NOT NULL,
	`builtin` integer DEFAULT false NOT NULL,
	`owner_id` integer,
	`public` integer DEFAULT true NOT NULL,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `layout_element` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`layout_id` integer NOT NULL,
	`parent_id` integer,
	`position` integer DEFAULT 0 NOT NULL,
	`type` text NOT NULL,
	`x` real DEFAULT 0 NOT NULL,
	`y` real DEFAULT 0 NOT NULL,
	`w` real DEFAULT 1 NOT NULL,
	`h` real DEFAULT 1 NOT NULL,
	`slot` text,
	`text` text,
	`src` text,
	`fill` text,
	`shape` text,
	`font` text,
	`size` real,
	`color` text,
	`bold` integer,
	`italic` integer,
	`align` text,
	`valign` text,
	`show_when` text,
	`show_unless` text,
	`options` text,
	FOREIGN KEY (`layout_id`) REFERENCES `layout`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "layout_element_type" CHECK(type IS NULL OR type IN ('text', 'shape', 'image', 'powerbi', 'view', 'table', 'items'))
);
--> statement-breakpoint
CREATE INDEX `layout_element_layout` ON `layout_element` (`layout_id`);--> statement-breakpoint
CREATE TABLE `measure` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`dataset_id` integer NOT NULL,
	`table_id` integer NOT NULL,
	`table_name` text NOT NULL,
	`name` text NOT NULL,
	`expression` text,
	`format` text,
	`description` text,
	`folder` text,
	`hidden` integer DEFAULT false NOT NULL,
	`total` text,
	FOREIGN KEY (`dataset_id`) REFERENCES `dataset`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`table_id`) REFERENCES `model_table`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `measure_table` ON `measure` (`table_id`);--> statement-breakpoint
CREATE INDEX `measure_dataset` ON `measure` (`dataset_id`);--> statement-breakpoint
CREATE TABLE `message` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`conversation_id` text NOT NULL,
	`position` integer NOT NULL,
	`role` text NOT NULL,
	`text` text DEFAULT '' NOT NULL,
	`data` text,
	FOREIGN KEY (`conversation_id`) REFERENCES `conversation`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `message_conversation` ON `message` (`conversation_id`);--> statement-breakpoint
CREATE TABLE `messenger` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`owner_id` integer,
	`name` text NOT NULL,
	`description` text,
	`instructions` text,
	`enabled` integer DEFAULT false NOT NULL,
	`mode` text DEFAULT 'all' NOT NULL,
	`audience` text DEFAULT 'all' NOT NULL,
	`max_per_hour` integer DEFAULT 20 NOT NULL,
	`check_seconds` integer DEFAULT 8 NOT NULL,
	`can_dax` integer DEFAULT true NOT NULL,
	`can_gif` integer DEFAULT true NOT NULL,
	`can_excel` integer DEFAULT false NOT NULL,
	`can_powerpoint` integer DEFAULT false NOT NULL,
	`can_powerbi` integer DEFAULT false NOT NULL,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `messenger_chat` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`messenger_id` integer NOT NULL,
	`chat_id` text NOT NULL,
	`name` text,
	FOREIGN KEY (`messenger_id`) REFERENCES `messenger`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `messenger_item` (
	`messenger_id` integer NOT NULL,
	`kind` text NOT NULL,
	`item_id` integer NOT NULL,
	PRIMARY KEY(`messenger_id`, `kind`, `item_id`),
	FOREIGN KEY (`messenger_id`) REFERENCES `messenger`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "messenger_item_kind" CHECK(kind IS NULL OR kind IN ('report', 'dataset', 'resource'))
);
--> statement-breakpoint
CREATE TABLE `model_column` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`dataset_id` integer NOT NULL,
	`table_id` integer NOT NULL,
	`table_name` text NOT NULL,
	`name` text NOT NULL,
	`data_type` text,
	`description` text,
	`hidden` integer DEFAULT false NOT NULL,
	`format` text,
	`expression` text,
	`category` text,
	`sort_by` text,
	`sample_values` text,
	FOREIGN KEY (`dataset_id`) REFERENCES `dataset`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`table_id`) REFERENCES `model_table`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `model_column_table` ON `model_column` (`table_id`);--> statement-breakpoint
CREATE INDEX `model_column_dataset` ON `model_column` (`dataset_id`);--> statement-breakpoint
CREATE TABLE `model_table` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`dataset_id` integer NOT NULL,
	`name` text NOT NULL,
	`description` text,
	`hidden` integer DEFAULT false NOT NULL,
	`kind` text,
	`row_count` integer,
	`expression` text,
	FOREIGN KEY (`dataset_id`) REFERENCES `dataset`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `model_table_dataset` ON `model_table` (`dataset_id`);--> statement-breakpoint
CREATE TABLE `ms_token` (
	`user_id` integer PRIMARY KEY NOT NULL,
	`refresh_token` text NOT NULL,
	`updated_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`user_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `page` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`name` text DEFAULT (lower(hex(randomblob(10)))) NOT NULL,
	`display_name` text NOT NULL,
	`position` integer DEFAULT 0 NOT NULL,
	`width` integer DEFAULT 1280 NOT NULL,
	`height` integer DEFAULT 720 NOT NULL,
	`hidden` integer DEFAULT false NOT NULL,
	`display_option` text,
	`page_type` text,
	`raw` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `page_report` ON `page` (`report_id`);--> statement-breakpoint
CREATE UNIQUE INDEX `page_name` ON `page` (`report_id`,`name`);--> statement-breakpoint
CREATE TABLE `page_property` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`page_id` integer NOT NULL,
	`object` text NOT NULL,
	`selector` text,
	`property` text NOT NULL,
	`value` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`page_id`) REFERENCES `page`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `page_property_page` ON `page_property` (`page_id`);--> statement-breakpoint
CREATE TABLE `presentation` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`title` text NOT NULL,
	`description` text,
	`owner_id` integer,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	`updated_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `presentation_state` (
	`conversation_id` text PRIMARY KEY NOT NULL,
	`presentation_id` integer,
	`slide_id` integer,
	`layout_id` integer,
	FOREIGN KEY (`conversation_id`) REFERENCES `conversation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`presentation_id`) REFERENCES `presentation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`slide_id`) REFERENCES `slide`(`id`) ON UPDATE no action ON DELETE set null,
	FOREIGN KEY (`layout_id`) REFERENCES `layout`(`id`) ON UPDATE no action ON DELETE set null
);
--> statement-breakpoint
CREATE TABLE `relationship` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`dataset_id` integer NOT NULL,
	`from_table` text NOT NULL,
	`from_column` text NOT NULL,
	`to_table` text NOT NULL,
	`to_column` text NOT NULL,
	`cardinality` text,
	`both_directions` integer DEFAULT false NOT NULL,
	`active` integer DEFAULT true NOT NULL,
	FOREIGN KEY (`dataset_id`) REFERENCES `dataset`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `relationship_dataset` ON `relationship` (`dataset_id`);--> statement-breakpoint
CREATE TABLE `report` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`name` text NOT NULL,
	`description` text,
	`url` text,
	`kind` text DEFAULT 'library' NOT NULL,
	`detail` text DEFAULT 'embed' NOT NULL,
	`format` text,
	`pbi_id` text,
	`workspace_id` text,
	`app_id` text,
	`dataset_id` integer,
	`pbi_dataset_id` text,
	`pbi_dataset_workspace_id` text,
	`file_id` text,
	`live` integer,
	`theme` text,
	`owner_id` integer,
	`public` integer DEFAULT true NOT NULL,
	`refreshed_at` text,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	`updated_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`dataset_id`) REFERENCES `dataset`(`id`) ON UPDATE no action ON DELETE set null,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "report_kind" CHECK(kind IS NULL OR kind IN ('library', 'pbix')),
	CONSTRAINT "report_detail" CHECK(detail IS NULL OR detail IN ('definition', 'embed'))
);
--> statement-breakpoint
CREATE INDEX `report_pbi` ON `report` (`pbi_id`);--> statement-breakpoint
CREATE TABLE `report_measure` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`table_name` text NOT NULL,
	`name` text NOT NULL,
	`expression` text NOT NULL,
	`data_type` text DEFAULT 'number' NOT NULL,
	`format` text,
	`description` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "report_measure_type" CHECK(data_type IS NULL OR data_type IN ('number', 'text'))
);
--> statement-breakpoint
CREATE INDEX `report_measure_report` ON `report_measure` (`report_id`);--> statement-breakpoint
CREATE TABLE `report_part` (
	`report_id` integer NOT NULL,
	`path` text NOT NULL,
	`payload` text NOT NULL,
	PRIMARY KEY(`report_id`, `path`),
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `report_state` (
	`conversation_id` text PRIMARY KEY NOT NULL,
	`report_id` integer,
	`page_name` text,
	`bookmark` text,
	`updated_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`conversation_id`) REFERENCES `conversation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `report_state_filter` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`conversation_id` text NOT NULL,
	`scope` text NOT NULL,
	`visual_name` text,
	`field` text NOT NULL,
	`operator` text DEFAULT 'in' NOT NULL,
	`values` text,
	FOREIGN KEY (`conversation_id`) REFERENCES `conversation`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "report_state_filter_scope" CHECK(scope IS NULL OR scope IN ('slicer', 'page', 'report'))
);
--> statement-breakpoint
CREATE INDEX `report_state_filter_conversation` ON `report_state_filter` (`conversation_id`);--> statement-breakpoint
CREATE TABLE `resource` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`name` text NOT NULL,
	`type` text,
	`description` text,
	`url` text NOT NULL,
	`folder_url` text,
	`drive_id` text,
	`item_id` text,
	`markdown` text,
	`characters` integer,
	`modified_at` text,
	`last_refresh` text,
	`error` text,
	`owner_id` integer,
	`public` integer DEFAULT true NOT NULL,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `resource_item` ON `resource` (`item_id`);--> statement-breakpoint
CREATE TABLE `session` (
	`id` text PRIMARY KEY NOT NULL,
	`user_id` integer,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL,
	`last_at` text,
	FOREIGN KEY (`user_id`) REFERENCES `user`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE TABLE `slide` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`presentation_id` integer NOT NULL,
	`position` integer DEFAULT 0 NOT NULL,
	`layout_id` integer,
	`markdown` text DEFAULT '' NOT NULL,
	`fields` text,
	`hidden` integer DEFAULT false NOT NULL,
	FOREIGN KEY (`presentation_id`) REFERENCES `presentation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`layout_id`) REFERENCES `layout`(`id`) ON UPDATE no action ON DELETE set null
);
--> statement-breakpoint
CREATE INDEX `slide_presentation` ON `slide` (`presentation_id`);--> statement-breakpoint
CREATE TABLE `slide_visual` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`presentation_id` integer NOT NULL,
	`slide_id` integer NOT NULL,
	`report_id` integer NOT NULL,
	`page_name` text,
	`visual_name` text,
	`slot` text,
	`x` real,
	`y` real,
	`w` real,
	`h` real,
	`position` integer DEFAULT 0 NOT NULL,
	FOREIGN KEY (`presentation_id`) REFERENCES `presentation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`slide_id`) REFERENCES `slide`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `slide_visual_slide` ON `slide_visual` (`slide_id`);--> statement-breakpoint
CREATE TABLE `slide_visual_filter` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`presentation_id` integer NOT NULL,
	`slide_visual_id` integer NOT NULL,
	`field` text NOT NULL,
	`operator` text DEFAULT 'in' NOT NULL,
	`values` text,
	FOREIGN KEY (`presentation_id`) REFERENCES `presentation`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`slide_visual_id`) REFERENCES `slide_visual`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `slide_visual_filter_visual` ON `slide_visual_filter` (`slide_visual_id`);--> statement-breakpoint
CREATE TABLE `source` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`analysis_id` integer NOT NULL,
	`type` text NOT NULL,
	`name` text NOT NULL,
	`dataset_id` integer,
	`file_id` text,
	`sheet` text,
	`raw_table` text,
	`row_count` integer,
	`columns` text,
	FOREIGN KEY (`analysis_id`) REFERENCES `analysis`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`dataset_id`) REFERENCES `dataset`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "source_type" CHECK(type IS NULL OR type IN ('semantic_model', 'raw_data'))
);
--> statement-breakpoint
CREATE INDEX `source_analysis` ON `source` (`analysis_id`);--> statement-breakpoint
CREATE TABLE `user` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`account` text NOT NULL,
	`name` text,
	`created_at` text DEFAULT CURRENT_TIMESTAMP NOT NULL
);
--> statement-breakpoint
CREATE UNIQUE INDEX `user_account_unique` ON `user` (`account`);--> statement-breakpoint
CREATE TABLE `visual` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`page_id` integer NOT NULL,
	`name` text DEFAULT (lower(hex(randomblob(10)))),
	`type` text NOT NULL,
	`title` text,
	`x` real DEFAULT 0 NOT NULL,
	`y` real DEFAULT 0 NOT NULL,
	`z` integer DEFAULT 0 NOT NULL,
	`width` real DEFAULT 400 NOT NULL,
	`height` real DEFAULT 250 NOT NULL,
	`tab_order` integer,
	`hidden` integer DEFAULT false NOT NULL,
	`group_name` text,
	`sort` text,
	`text` text,
	`raw` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`page_id`) REFERENCES `page`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `visual_page` ON `visual` (`page_id`);--> statement-breakpoint
CREATE INDEX `visual_report` ON `visual` (`report_id`);--> statement-breakpoint
CREATE TABLE `visual_field` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`visual_id` integer NOT NULL,
	`role` text NOT NULL,
	`position` integer DEFAULT 0 NOT NULL,
	`field` text NOT NULL,
	`display_name` text,
	`active` integer,
	`raw` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`visual_id`) REFERENCES `visual`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE INDEX `visual_field_visual` ON `visual_field` (`visual_id`);--> statement-breakpoint
CREATE INDEX `visual_field_report` ON `visual_field` (`report_id`);--> statement-breakpoint
CREATE TABLE `visual_property` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`report_id` integer NOT NULL,
	`visual_id` integer NOT NULL,
	`container` text DEFAULT 'visual' NOT NULL,
	`object` text NOT NULL,
	`selector` text,
	`property` text NOT NULL,
	`value` text,
	FOREIGN KEY (`report_id`) REFERENCES `report`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`visual_id`) REFERENCES `visual`(`id`) ON UPDATE no action ON DELETE cascade,
	CONSTRAINT "visual_property_container" CHECK(container IS NULL OR container IN ('visual', 'frame'))
);
--> statement-breakpoint
CREATE INDEX `visual_property_visual` ON `visual_property` (`visual_id`);--> statement-breakpoint
CREATE INDEX `visual_property_report` ON `visual_property` (`report_id`);--> statement-breakpoint
CREATE TABLE `visual_role` (
	`visual_type` text NOT NULL,
	`role` text NOT NULL,
	`position` integer NOT NULL,
	PRIMARY KEY(`visual_type`, `role`)
);
