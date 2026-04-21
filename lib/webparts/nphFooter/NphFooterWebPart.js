var __extends = (this && this.__extends) || (function () {
    var extendStatics = function (d, b) {
        extendStatics = Object.setPrototypeOf ||
            ({ __proto__: [] } instanceof Array && function (d, b) { d.__proto__ = b; }) ||
            function (d, b) { for (var p in b) if (Object.prototype.hasOwnProperty.call(b, p)) d[p] = b[p]; };
        return extendStatics(d, b);
    };
    return function (d, b) {
        if (typeof b !== "function" && b !== null)
            throw new TypeError("Class extends value " + String(b) + " is not a constructor or null");
        extendStatics(d, b);
        function __() { this.constructor = d; }
        d.prototype = b === null ? Object.create(b) : (__.prototype = b.prototype, new __());
    };
})();
var __awaiter = (this && this.__awaiter) || function (thisArg, _arguments, P, generator) {
    function adopt(value) { return value instanceof P ? value : new P(function (resolve) { resolve(value); }); }
    return new (P || (P = Promise))(function (resolve, reject) {
        function fulfilled(value) { try { step(generator.next(value)); } catch (e) { reject(e); } }
        function rejected(value) { try { step(generator["throw"](value)); } catch (e) { reject(e); } }
        function step(result) { result.done ? resolve(result.value) : adopt(result.value).then(fulfilled, rejected); }
        step((generator = generator.apply(thisArg, _arguments || [])).next());
    });
};
var __generator = (this && this.__generator) || function (thisArg, body) {
    var _ = { label: 0, sent: function() { if (t[0] & 1) throw t[1]; return t[1]; }, trys: [], ops: [] }, f, y, t, g;
    return g = { next: verb(0), "throw": verb(1), "return": verb(2) }, typeof Symbol === "function" && (g[Symbol.iterator] = function() { return this; }), g;
    function verb(n) { return function (v) { return step([n, v]); }; }
    function step(op) {
        if (f) throw new TypeError("Generator is already executing.");
        while (g && (g = 0, op[0] && (_ = 0)), _) try {
            if (f = 1, y && (t = op[0] & 2 ? y["return"] : op[0] ? y["throw"] || ((t = y["return"]) && t.call(y), 0) : y.next) && !(t = t.call(y, op[1])).done) return t;
            if (y = 0, t) op = [op[0] & 2, t.value];
            switch (op[0]) {
                case 0: case 1: t = op; break;
                case 4: _.label++; return { value: op[1], done: false };
                case 5: _.label++; y = op[1]; op = [0]; continue;
                case 7: op = _.ops.pop(); _.trys.pop(); continue;
                default:
                    if (!(t = _.trys, t = t.length > 0 && t[t.length - 1]) && (op[0] === 6 || op[0] === 2)) { _ = 0; continue; }
                    if (op[0] === 3 && (!t || (op[1] > t[0] && op[1] < t[3]))) { _.label = op[1]; break; }
                    if (op[0] === 6 && _.label < t[1]) { _.label = t[1]; t = op; break; }
                    if (t && _.label < t[2]) { _.label = t[2]; _.ops.push(op); break; }
                    if (t[2]) _.ops.pop();
                    _.trys.pop(); continue;
            }
            op = body.call(thisArg, _);
        } catch (e) { op = [6, e]; y = 0; } finally { f = t = 0; }
        if (op[0] & 5) throw op[1]; return { value: op[0] ? op[1] : void 0, done: true };
    }
};
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { spfi, SPFx } from '@pnp/sp';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
var NphFooterWebPart = /** @class */ (function (_super) {
    __extends(NphFooterWebPart, _super);
    function NphFooterWebPart() {
        return _super !== null && _super.apply(this, arguments) || this;
    }
    NphFooterWebPart.prototype.onInit = function () {
        return __awaiter(this, void 0, void 0, function () {
            return __generator(this, function (_a) {
                switch (_a.label) {
                    case 0: return [4 /*yield*/, _super.prototype.onInit.call(this)];
                    case 1:
                        _a.sent();
                        this._sp = spfi().using(SPFx(this.context));
                        return [2 /*return*/];
                }
            });
        });
    };
    NphFooterWebPart.prototype.render = function () {
        console.log("NPHFooter: render() fired");
        this._renderFooterAsync().catch(function (err) {
            console.error("Footer render failed:", err);
        });
    };
    NphFooterWebPart.prototype._renderFooterAsync = function () {
        return __awaiter(this, void 0, void 0, function () {
            var contentItem, footerLeftContent, navItems, navLinksHtml, usefulItems, usefulLinksHtml, err_1, message;
            return __generator(this, function (_a) {
                switch (_a.label) {
                    case 0:
                        _a.trys.push([0, 4, , 5]);
                        console.log("NPHFooter: starting render");
                        return [4 /*yield*/, this._sp.web.lists.getByTitle("Content").items
                                .filter("Title eq 'Footer Left Column'")
                                .select("Content")
                                .top(1)()];
                    case 1:
                        contentItem = _a.sent();
                        console.log("NPHFooter: Content query result", contentItem);
                        footerLeftContent = contentItem.length > 0 ? contentItem[0].Content : "";
                        return [4 /*yield*/, this._sp.web.lists.getByTitle("Navigation").items
                                .filter("Title ne 'Home'")
                                .orderBy("SortOrder", true)
                                .select("Title", "PageLink", "Target")()];
                    case 2:
                        navItems = _a.sent();
                        console.log("NPHFooter: Navigation query result", navItems);
                        navLinksHtml = navItems.map(function (item) {
                            return "<a href=\"".concat(item.PageLink, "\" target=\"").concat(item.Target, "\" class=\"footer-link\" data-interception=\"off\">").concat(item.Title, "</a><br>");
                        }).join("");
                        return [4 /*yield*/, this._sp.web.lists.getByTitle("UsefulLinks").items
                                .filter("Title ne 'Home'")
                                .orderBy("SortOrder", true)
                                .select("Title", "PageLink", "Target")()];
                    case 3:
                        usefulItems = _a.sent();
                        console.log("NPHFooter: UsefulLinks query result", usefulItems);
                        usefulLinksHtml = usefulItems.map(function (item) {
                            return "<a href=\"".concat(item.PageLink, "\" target=\"").concat(item.Target, "\" class=\"footer-link\" data-interception=\"off\">").concat(item.Title, "</a><br>");
                        }).join("");
                        // ===== Build the HTML =====
                        this.domElement.innerHTML = "\n      <div class=\"container-fluid bg-teal text-white py-5\">\n        <div class=\"row\">\n          <div class=\"col-12\">\n            <div class=\"container\">\n              <div class=\"row\">\n                <div class=\"col-6 text-white\" style=\"font-size: 14px; padding-right:25px\">\n                  <img src=\"https://collaboration.merck.com/sites/GRLNewProductsHub/SiteAssets/images/msd-logo-green.jpg\"><br>\n                  ".concat(footerLeftContent, "\n                  <br>\n                </div>\n                <div class=\"col-3\">\n                  <strong>Product Hub</strong><br><br>\n                  ").concat(navLinksHtml, "\n                </div>\n                <div class=\"col-3\">\n                  <strong>Useful Links</strong><br><br>\n                  ").concat(usefulLinksHtml, "\n                </div>\n              </div>\n            </div>\n          </div>\n        </div>\n      </div>");
                        return [3 /*break*/, 5];
                    case 4:
                        err_1 = _a.sent();
                        console.error("NPHFooter: caught error", err_1);
                        message = err_1 instanceof Error ? err_1.message : JSON.stringify(err_1);
                        this.domElement.innerHTML = "<div style=\"color:red;\">Error loading footer data: ".concat(message, "</div>");
                        return [3 /*break*/, 5];
                    case 5: return [2 /*return*/];
                }
            });
        });
    };
    Object.defineProperty(NphFooterWebPart.prototype, "dataVersion", {
        get: function () {
            return Version.parse('1.0');
        },
        enumerable: false,
        configurable: true
    });
    NphFooterWebPart.prototype.getPropertyPaneConfiguration = function () {
        return {
            pages: []
        };
    };
    return NphFooterWebPart;
}(BaseClientSideWebPart));
export default NphFooterWebPart;
//# sourceMappingURL=NphFooterWebPart.js.map