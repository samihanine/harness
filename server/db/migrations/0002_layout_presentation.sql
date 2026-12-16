ALTER TABLE `layout` ADD `presentation_id` integer REFERENCES presentation(id) ON DELETE set null;
