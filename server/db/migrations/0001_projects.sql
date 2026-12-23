-- What a Teams assistant worked with goes to its project (its folder becomes one): the items to use first.
UPDATE `project` SET `kind` = 'project', `favorites` = (SELECT group_concat(i.`kind` || ':' || i.`item_id`, ', ') FROM `messenger_item` i JOIN `messenger` m ON m.`id` = i.`messenger_id` WHERE m.`project_id` = `project`.`id`) WHERE `id` IN (SELECT `project_id` FROM `messenger` WHERE `project_id` IS NOT NULL);--> statement-breakpoint
DROP TABLE `messenger_item`;--> statement-breakpoint
ALTER TABLE `messenger` ADD `can_files` integer DEFAULT false NOT NULL;--> statement-breakpoint
ALTER TABLE `messenger_chat` ADD `enabled` integer DEFAULT false NOT NULL;--> statement-breakpoint
ALTER TABLE `project` ADD `excluded` text;--> statement-breakpoint
ALTER TABLE `project` ADD `commands` integer DEFAULT false NOT NULL;--> statement-breakpoint
-- Answers are turned on or off chat by chat.
UPDATE `messenger_chat` SET `enabled` = coalesce((SELECT m.`enabled` FROM `messenger` m WHERE m.`id` = `messenger_chat`.`messenger_id`), 0);--> statement-breakpoint
UPDATE `messenger` SET `enabled` = 1;
