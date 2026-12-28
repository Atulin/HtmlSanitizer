import { type AttributeName, attributes } from "./lists/attributes.js";
import { type CssPropertyName, cssProperties } from "./lists/css.js";
import { type ProtocolName, protocols } from "./lists/protocols.js";
import { type TagName, tags } from "./lists/tags.js";
import { type UriAttributeName, uriAttributes } from "./lists/uri.js";

type Whitelist<T extends string> = Record<string, boolean> & Record<T, boolean>;

const makeWhitelist = <T extends string>(items: readonly T[]): Whitelist<T> => {
	return Object.fromEntries(
		items.map((item) => [item, true]),
	) as Whitelist<T>;
};

export class HtmlSanitizer {
	public tagWhitelist = makeWhitelist<TagName>(tags);
	public attributeWhitelist = makeWhitelist<AttributeName>(attributes);
	public cssWhitelist = makeWhitelist<CssPropertyName>(cssProperties);
	public uriAttributes = makeWhitelist<UriAttributeName>(uriAttributes);
	public schemaWhiteList = makeWhitelist<ProtocolName>(protocols);

	private contentTagWhiteList: Record<string, boolean> = {
		FORM: true,
		"GOOGLE-SHEETS-HTML-ORIGIN": true,
	}; //tags that will be converted to DIVs

	public SanitizeHtml = (
		htmlString: string,
		extraSelector?: string,
		filter?: (element: HTMLElement) => boolean,
	): string => {
		let input = htmlString.trim();
		if (input === "") {
			return "";
		}

		//firefox "bogus node" workaround for wysiwyg's
		if (input === "<br>") {
			return "";
		}

		if (input.indexOf("<body") === -1) {
			input = `<body>${input}</body>`;
		} //add "body" otherwise some tags are skipped, like <style>

		const parser = new DOMParser();

		const doc = parser.parseFromString(input, "text/html");

		//DOM clobbering check
		if (doc.body.tagName !== "BODY") {
			doc.body.remove();
		}

		if (typeof doc.createElement !== "function") {
			(doc.createElement as unknown as HTMLElement).remove();
		}

		const allowedSchemas = Object.entries(this.schemaWhiteList)
			.filter(([_, allowed]) => allowed)
			.map(([key]) => key);

		const makeSanitizedCopy = (node: HTMLElement | Node): Node => {
			let newNode: HTMLElement | Node;
			if (node.nodeType === Node.TEXT_NODE) {
				newNode = node.cloneNode(true);
			} else if (
				node.nodeType === Node.ELEMENT_NODE &&
				node instanceof HTMLElement &&
				(this.tagWhitelist[node.tagName] ||
					this.contentTagWhiteList[node.tagName] ||
					(extraSelector && node.matches(extraSelector))) &&
				(!filter || filter(node))
			) {
				//is tag allowed?
				if (this.contentTagWhiteList[node.tagName]) {
					newNode = doc.createElement("DIV");
				} //convert to DIV
				else {
					newNode = doc.createElement(node.tagName);
				}

				for (let i = 0; i < node.attributes.length; i++) {
					const attr = node.attributes[i];
					if (
						this.attributeWhitelist[attr.name] &&
						!(attr.value in doc)
					) {
						if (attr.name === "style") {
							for (let s = 0; s < node.style.length; s++) {
								const styleName = node.style[s];
								if (
									this.cssWhitelist[styleName] &&
									newNode instanceof HTMLElement
								) {
									newNode.style.setProperty(
										styleName,
										node.style.getPropertyValue(styleName),
									);
								}
							}
						} else if (newNode instanceof HTMLElement) {
							if (this.uriAttributes[attr.name]) {
								//if this is an "uri" attribute, that can have "JavaScript:" or something
								if (
									attr.value.indexOf(":") > -1 &&
									!this.startsWithAny(
										attr.value,
										allowedSchemas,
									)
								) {
									continue;
								}
							}
							newNode.setAttribute(attr.name, attr.value);
						}
					}
				}

				for (let i = 0; i < node.childNodes.length; i++) {
					const subCopy = makeSanitizedCopy(node.childNodes[i]);
					newNode.appendChild(subCopy);
				}

				//remove useless empty spans (lots of those when pasting from MS Outlook)
				if (
					newNode instanceof HTMLElement &&
					(newNode.tagName === "SPAN" ||
						newNode.tagName === "B" ||
						newNode.tagName === "I" ||
						newNode.tagName === "U") &&
					newNode.innerHTML.trim() === ""
				) {
					return doc.createDocumentFragment();
				}
			} else {
				newNode = doc.createDocumentFragment();
			}
			return newNode;
		};

		const resultElement = makeSanitizedCopy(doc.body);

		return (resultElement as HTMLElement).innerHTML.replace(
			/div><div/g,
			"div>\n<div",
		); //replace is just for cleaner code
	};

	private startsWithAny(str: string, substrings: string[]): boolean {
		for (let i = 0; i < substrings.length; i++) {
			if (str.indexOf(substrings[i]) === 0) {
				return true;
			}
		}
		return false;
	}
}
