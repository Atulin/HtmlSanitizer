export const protocols = [
	"http:",
	"https:",
	"data:",
	"m-files:",
	"file:",
	"ftp:",
	"mailto:",
	"pw:",
] as const;

export type ProtocolName = (typeof protocols)[number];
