/*
 * Third-party code (docx image module for docxtemplater), see ./index.mjs for provenance and license.
 * Derived from docxtemplater-image-module-free 1.1.1 js/imgManager.js
 * Modified: ES module, removed pptx paths (fileType argument, ppt prefix, ../media prefix).
 *   Relationship part of "<folder>/<name>.xml" is "<folder>/_rels/<name>.xml.rels" for any name and folder (upstream kept only
 *   the trailing [a-zA-Z0-9]+ of the name and always used "word/_rels"), and media targets are relative to that folder
 *   (just the file name when the part itself is in "word/media").
 *   The "Relationships" element and the largest relationship id are looked up once per instance, then the id is incremented.
 */
/* eslint-disable */

import path from 'path'
import DocUtils from './docUtils.mjs'

var _createClass = function () { function defineProperties(target, props) { for (var i = 0; i < props.length; i++) { var descriptor = props[i]; descriptor.enumerable = descriptor.enumerable || false; descriptor.configurable = true; if ("value" in descriptor) descriptor.writable = true; Object.defineProperty(target, descriptor.key, descriptor); } } return function (Constructor, protoProps, staticProps) { if (protoProps) defineProperties(Constructor.prototype, protoProps); if (staticProps) defineProperties(Constructor, staticProps); return Constructor; }; }();

function _classCallCheck(instance, Constructor) { if (!(instance instanceof Constructor)) { throw new TypeError("Cannot call a class as a function"); } }

var extensionRegex = /[^.]+\.([^.]+)/;

var rels = {
	getPrefix: function getPrefix() {
		return "word";
	},
	getFileTypeName: function getFileTypeName() {
		return "document";
	},
	getRelsFileName: function getRelsFileName(fileName) {
		return path.posix.basename(fileName) + ".rels";
	},
	getRelsFilePath: function getRelsFilePath(fileName) {
		return path.posix.join(path.posix.dirname(fileName), "_rels", rels.getRelsFileName(fileName));
	},
	getMediaPrefix: function getMediaPrefix(fileName) {
		return path.posix.relative("/" + path.posix.dirname(fileName), "/" + rels.getPrefix() + "/media");
	}
};

export default (function () {
	function ImgManager(zip, fileName, xmlDocuments) {
		_classCallCheck(this, ImgManager);

		this.fileName = fileName;
		this.prefix = rels.getPrefix();
		this.zip = zip;
		this.xmlDocuments = xmlDocuments;
		this.fileTypeName = rels.getFileTypeName();
		this.mediaPrefix = rels.getMediaPrefix(fileName);
		var relsFilePath = rels.getRelsFilePath(fileName);
		this.relsDoc = xmlDocuments[relsFilePath] || this.createEmptyRelsDoc(xmlDocuments, relsFilePath);
		this.relationships = this.relsDoc.getElementsByTagName("Relationships")[0];
		this.maxRid = this.loadImageRels();
	}

	_createClass(ImgManager, [{
		key: "createEmptyRelsDoc",
		value: function createEmptyRelsDoc(xmlDocuments, relsFileName) {
			var mainRels = this.prefix + "/_rels/" + this.fileTypeName + ".xml.rels";
			var doc = xmlDocuments[mainRels];
			if (!doc) {
				var err = new Error("Could not copy from empty relsdoc");
				err.properties = {
					mainRels: mainRels,
					relsFileName: relsFileName,
					files: Object.keys(this.zip.files)
				};
				throw err;
			}
			var relsDoc = DocUtils.str2xml(DocUtils.xml2str(doc));
			var relationships = relsDoc.getElementsByTagName("Relationships")[0];
			var relationshipChilds = relationships.getElementsByTagName("Relationship");
			for (var i = 0, l = relationshipChilds.length; i < l; i++) {
				relationships.removeChild(relationshipChilds[i]);
			}
			xmlDocuments[relsFileName] = relsDoc;
			return relsDoc;
		}
	}, {
		key: "loadImageRels",
		value: function loadImageRels() {
			var iterable = this.relsDoc.getElementsByTagName("Relationship");
			return Array.prototype.reduce.call(iterable, function (max, relationship) {
				var id = relationship.getAttribute("Id");
				if (/^rId[0-9]+$/.test(id)) {
					return Math.max(max, parseInt(id.substr(3), 10));
				}
				return max;
			}, 0);
		}
		// Add an extension type in the [Content_Types.xml], is used if for example you want word to be able to read png files (for every extension you add you need a contentType)

	}, {
		key: "addExtensionRels",
		value: function addExtensionRels(contentType, extension) {
			var contentTypeDoc = this.xmlDocuments["[Content_Types].xml"];
			var defaultTags = contentTypeDoc.getElementsByTagName("Default");
			var extensionRegistered = Array.prototype.some.call(defaultTags, function (tag) {
				return tag.getAttribute("Extension") === extension;
			});
			if (extensionRegistered) {
				return;
			}
			var types = contentTypeDoc.getElementsByTagName("Types")[0];
			var newTag = contentTypeDoc.createElement("Default");
			newTag.namespaceURI = null;
			newTag.setAttribute("ContentType", contentType);
			newTag.setAttribute("Extension", extension);
			types.appendChild(newTag);
		}
		// Add an image and returns it's Rid

	}, {
		key: "addImageRels",
		value: function addImageRels(imageName, imageData, i) {
			if (i == null) {
				i = 0;
			}
			var realImageName = i === 0 ? imageName : imageName + ("(" + i + ")");
			var imagePath = this.prefix + "/media/" + realImageName;
			if (this.zip.files[imagePath] != null) {
				return this.addImageRels(imageName, imageData, i + 1);
			}
			var image = {
				name: imagePath,
				data: imageData,
				options: {
					binary: true
				}
			};
			this.zip.file(image.name, image.data, image.options);
			var extension = realImageName.replace(extensionRegex, "$1");
			this.addExtensionRels("image/" + extension, extension);
			var newTag = this.relsDoc.createElement("Relationship");
			newTag.namespaceURI = null;
			this.maxRid++;
			var maxRid = this.maxRid;
			newTag.setAttribute("Id", "rId" + maxRid);
			newTag.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
			newTag.setAttribute("Target", path.posix.join(this.mediaPrefix, realImageName));
			this.relationships.appendChild(newTag);
			return maxRid;
		}
	}]);

	return ImgManager;
})();
