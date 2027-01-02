/*
 * Image module for docxtemplater (docx only), vendored into w-tmper-docx.
 *
 * Derived from docxtemplater-image-module-free 1.1.1 (js/index.js, babel compiled output)
 *   author: Dk Saha, license: MIT, repository: https://github.com/evilc0des/docxtemplater-image-module-free
 * which is a free edition of docxtemplater-image-module
 *   Copyright (c) 2013 Edgar HIPP, dual licensed under the MIT license or the GPLv3 (used here under the MIT license)
 *
 * The MIT License
 * Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated
 * documentation files (the "Software"), to deal in the Software without restriction, including without limitation
 * the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software,
 * and to permit persons to whom the Software is furnished to do so, subject to the following conditions:
 * The above copyright notice and this permission notice shall be included in all copies or substantial portions
 * of the Software. THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND. The full license text is in
 * the LICENSE file at the root of the w-tmper-docx package.
 *
 * Modifications for w-tmper-docx:
 *   - CommonJS converted to ES modules (index.mjs, imgManager.mjs, templates.mjs, docUtils.mjs).
 *   - Removed the pptx path (slide parsing, pptx picture rendering and template, ppt prefix of imgManager) and with it
 *     the xmldom dependency, which was only used to parse pptx slides. Only docx is supported.
 *   - optionsTransformer throws when the template is not docx (instead of silently using the docx path).
 *   - getNextImageName skips image_generated_N.png names that already exist in the template zip, so that the generated
 *     file keeps the .png extension (upstream falls back to "<name>(1)" in ImgManager, giving the extension "png(1)").
 *   - "%%" tags replace the whole paragraph (expandTo "w:p"); upstream replaced only the w:t, leaving a w:p inside a w:r.
 *     options.notAlone(tagName) is called (and must throw) when the paragraph holds anything except the elements known to
 *     have no content (emptyElements, paragraph and run properties, blank text); an empty value removes only the w:t, as
 *     for "%" tags, so the paragraph is kept. A blank may be written as a character reference (readCharRefs).
 *   - render and resolve share one ImgManager per xml file (getImgManager), so that the relationship ids of the file are
 *     scanned only once; resolve leaves an empty value to render.
 */
/* eslint-disable */

import Docxtemplater from 'docxtemplater'
import templates from './templates.mjs'
import ImgManager from './imgManager.mjs'

var _typeof = typeof Symbol === "function" && typeof Symbol.iterator === "symbol" ? function (obj) { return typeof obj; } : function (obj) { return obj && typeof Symbol === "function" && obj.constructor === Symbol && obj !== Symbol.prototype ? "symbol" : typeof obj; };

var _createClass = function () { function defineProperties(target, props) { for (var i = 0; i < props.length; i++) { var descriptor = props[i]; descriptor.enumerable = descriptor.enumerable || false; descriptor.configurable = true; if ("value" in descriptor) descriptor.writable = true; Object.defineProperty(target, descriptor.key, descriptor); } } return function (Constructor, protoProps, staticProps) { if (protoProps) defineProperties(Constructor.prototype, protoProps); if (staticProps) defineProperties(Constructor, staticProps); return Constructor; }; }();

function _classCallCheck(instance, Constructor) { if (!(instance instanceof Constructor)) { throw new TypeError("Cannot call a class as a function"); } }

var DocUtils = Docxtemplater.DocUtils;

function isNaN(number) {
	return !(number === number);
}

var moduleName = "open-xml-templating/docxtemplater-image-module";

// w-tmper-docx: elements of a paragraph that have no content; a centered image may replace them, anything else would be silently dropped
// (w:ins is the wrapper of a tracked insertion: what it holds is read as the rest)
var emptyElements = ["w:p", "w:r", "w:t", "w:tab", "w:ptab", "w:bookmarkStart", "w:bookmarkEnd", "w:permStart", "w:permEnd", "w:lastRenderedPageBreak", "w:proofErr", "w:ins"];

// w-tmper-docx: a comment, a processing instruction, a tag (its quoted attribute values may hold ">") or a text
var tokenRegex = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<(\/?)([^\s\/>]+)(?:"[^"]*"|'[^']*'|[^>"'])*?(\/?)>|[^<]+/g;

// w-tmper-docx: text with its decimal and hexadecimal character references replaced by the characters. What is not a reference to a character
// of xml 1.0 (&#0;, &#11;, &nbsp;) is left as it is, so it is read as content; so are the five predefined entities, none of which is a blank
function readCharRefs(text) {
	return text.replace(/&#(?:x([0-9a-fA-F]+)|([0-9]+));/g, function (ref, hex, dec) {
		var code = hex ? parseInt(hex, 16) : parseInt(dec, 10);
		var isChar = code === 9 || code === 10 || code === 13 || code >= 32 && code <= 0x10ffff;
		return isChar ? String.fromCodePoint(code) : ref;
	});
}

// w-tmper-docx: whether the parts on one side of a tag hold content; the xml of one side is not balanced, so it is read token by token
function hasContent(parts) {
	if (parts.some(isPlaceholder)) {
		return true;
	}
	var xml = parts.map(function (p) {
		return p.value;
	}).join("");
	var inPr = null; // the w:pPr or w:rPr being read: formatting only, except a section break
	var depth = 0; // a tracked change of the formatting holds another w:pPr or w:rPr
	return Array.from(xml.matchAll(tokenRegex)).some(function (m) {
		var isEnd = m[1] === "/";
		var name = m[2];
		if (name === undefined) {
			return m[0][0] !== "<" && /\S/.test(readCharRefs(m[0]));
		}
		if (name === "w:sectPr") {
			return true;
		}
		if (inPr !== null) {
			if (name === inPr && m[3] !== "/") {
				depth += isEnd ? -1 : 1;
				if (depth === 0) {
					inPr = null;
				}
			}
			return false;
		}
		if (name === "w:pPr" || name === "w:rPr") {
			if (!isEnd && m[3] !== "/") {
				inPr = name;
				depth = 1;
			}
			return false;
		}
		return emptyElements.indexOf(name) === -1;
	});
}

function isPlaceholder(part) {
	return part.type === "placeholder";
}

function isTag(part) {
	return part.type === "tag";
}

// w-tmper-docx: xml of the paragraph around a centered tag without the w:t that holds the tag
function getEmptyParagraph(part) {
	var leftParts = part.expanded[0];
	var rightParts = part.expanded[1];
	// a w:t holds only text, so the nearest xml tag on each side is its start and its end
	var start = leftParts.map(isTag).lastIndexOf(true);
	var end = rightParts.findIndex(isTag);
	return leftParts.slice(0, start).concat(rightParts.slice(end + 1)).map(function (p) {
		return p.value;
	});
}

var ImageModule = function () {
	function ImageModule(options) {
		_classCallCheck(this, ImageModule);

		this.name = "ImageModule";
		this.options = options || {};
		this.imgManagers = Object.create(null);
		if (this.options.centered == null) {
			this.options.centered = false;
		}
		if (this.options.getImage == null) {
			throw new Error("You should pass getImage");
		}
		if (this.options.getSize == null) {
			throw new Error("You should pass getSize");
		}
		this.imageNumber = 1;
	}

	_createClass(ImageModule, [{
		key: "optionsTransformer",
		value: function optionsTransformer(options, docxtemplater) {
			var relsFiles = docxtemplater.zip.file(/\.xml\.rels/).concat(docxtemplater.zip.file(/\[Content_Types\].xml/)).map(function (file) {
				return file.name;
			});
			this.fileTypeConfig = docxtemplater.fileTypeConfig;
			this.fileType = docxtemplater.fileType;
			if (this.fileType !== "docx") {
				throw new Error("ImageModule only supports docx templates, got fileType: " + this.fileType);
			}
			this.zip = docxtemplater.zip;
			options.xmlFileNames = options.xmlFileNames.concat(relsFiles);
			return options;
		}
	}, {
		key: "set",
		value: function set(options) {
			if (options.zip) {
				this.zip = options.zip;
			}
			if (options.xmlDocuments) {
				this.xmlDocuments = options.xmlDocuments;
			}
		}
	}, {
		key: "parse",
		value: function parse(placeHolderContent) {
			var module = moduleName;
			var type = "placeholder";
			if (this.options.setParser) {
				return this.options.setParser(placeHolderContent);
			}
			if (placeHolderContent.substring(0, 2) === "%%") {
				return { type: type, value: placeHolderContent.substr(2), module: module, centered: true, expandTo: "w:p" };
			}
			if (placeHolderContent.substring(0, 1) === "%") {
				return { type: type, value: placeHolderContent.substr(1), module: module, centered: false };
			}
			return null;
		}
	}, {
		key: "postparse",
		value: function postparse(parsed) {
			var expandTo = this.options.centered ? "w:p" : "w:t";
			var notAlone = this.options.notAlone;
			var outside = null;
			var expanded = DocUtils.traits.expandToOne(parsed, {
				moduleName: moduleName,
				expandTo: expandTo,
				getInner: function getInner(_ref) {
					var part = _ref.part;
					if (part.centered && (hasContent(_ref.leftParts) || hasContent(_ref.rightParts))) {
						notAlone(part.value);
					}
					return part;
				},
				onError: function onError(_ref2) {
					// no paragraph around the tag, e.g. the loop tags are in the same paragraph; errors thrown here would be collected by expandToOne
					if (_ref2.part.centered && outside === null) {
						outside = _ref2.part;
					}
				}
			});
			if (outside !== null) {
				notAlone(outside.value);
			}
			return expanded;
		}
	}, {
		key: "render",
		value: function render(part, options) {
			if (!part.type === "placeholder" || part.module !== moduleName) {
				return null;
			}
			var tagValue = options.scopeManager.getValue(part.value, {
				part: part
			});
			if (!tagValue) {
				return { value: part.centered ? getEmptyParagraph(part) : this.fileTypeConfig.tagTextXml };
			} else if ((typeof tagValue === "undefined" ? "undefined" : _typeof(tagValue)) === "object") {
				return this.getRenderedPart(part, tagValue.rId, tagValue.sizePixel);
			}

			var imgManager = this.getImgManager(options.filePath);
			var imgBuffer = this.options.getImage(tagValue, part.value);
			var rId = imgManager.addImageRels(this.getNextImageName(), imgBuffer);
			var sizePixel = this.options.getSize(imgBuffer, tagValue, part.value);
			return this.getRenderedPart(part, rId, sizePixel);
		}
	}, {
		key: "resolve",
		value: function resolve(part, options) {
			var _this = this;

			if (!part.type === "placeholder" || part.module !== moduleName) {
				return null;
			}
			var value = options.scopeManager.getValue(part.value, {
				part: part
			});
			if (!value) {
				return Promise.resolve(value);
			}
			var imgManager = this.getImgManager(options.filePath);
			return new Promise(function (resolve) {
				var imgBuffer = _this.options.getImage(value, part.value);
				resolve(imgBuffer);
			}).then(function (imgBuffer) {
				var rId = imgManager.addImageRels(_this.getNextImageName(), imgBuffer);
				return new Promise(function (resolve) {
					var sizePixel = _this.options.getSize(imgBuffer, value, part.value);
					resolve(sizePixel);
				}).then(function (sizePixel) {
					return {
						rId: rId,
						sizePixel: sizePixel
					};
				});
			});
		}
	}, {
		key: "getImgManager",
		value: function getImgManager(filePath) {
			var imgManager = this.imgManagers[filePath];
			if (!imgManager) {
				imgManager = new ImgManager(this.zip, filePath, this.xmlDocuments);
				this.imgManagers[filePath] = imgManager;
			}
			return imgManager;
		}
	}, {
		key: "getRenderedPart",
		value: function getRenderedPart(part, rId, sizePixel) {
			if (isNaN(rId)) {
				throw new Error("rId is NaN, aborting");
			}
			var size = [DocUtils.convertPixelsToEmus(sizePixel[0]), DocUtils.convertPixelsToEmus(sizePixel[1])];
			var centered = this.options.centered || part.centered;
			var newText = this.getRenderedPartDocx(rId, size, centered);
			return { value: newText };
		}
	}, {
		key: "getRenderedPartDocx",
		value: function getRenderedPartDocx(rId, size, centered) {
			return centered ? templates.getImageXmlCentered(rId, size) : templates.getImageXml(rId, size);
		}
	}, {
		key: "getNextImageName",
		value: function getNextImageName() {
			var name = "image_generated_" + this.imageNumber + ".png";
			// w-tmper-docx: skip numbers whose media file already exists in the template (e.g. re-templating an output of this tool),
			// otherwise ImgManager.addImageRels appends "(1)" to the file name and registers the content type "image/png(1)"
			while (this.zip.files["word/media/" + name] != null) {
				this.imageNumber++;
				name = "image_generated_" + this.imageNumber + ".png";
			}
			this.imageNumber++;
			return name;
		}
	}]);

	return ImageModule;
}();

export default ImageModule;
