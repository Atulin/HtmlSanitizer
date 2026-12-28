export const cssProperties = [
	"align",
	"background-color",
	"color",
	"font-size",
	"font-weight",
	"height",
	"text-align",
	"text-decoration",
	"width",
] as const;

export type CssPropertyName = (typeof cssProperties)[number];
