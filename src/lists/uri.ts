export const uriAttributes = ["href", "action", "src"] as const;

export type UriAttributeName = (typeof uriAttributes)[number];
