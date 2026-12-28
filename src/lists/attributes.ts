export const attributes = [
	"align",
	"color",
	"controls",
	"height",
	"href",
	"id",
	"src",
	"style",
	"target",
	"title",
	"type",
	"width",
] as const;

export type AttributeName = (typeof attributes)[number];
