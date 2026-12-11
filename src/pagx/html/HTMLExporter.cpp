/////////////////////////////////////////////////////////////////////////////////////////////////
//
//  Tencent is pleased to support the open source community by making libpag available.
//
//  Copyright (C) 2026 Tencent. All rights reserved.
//
//  Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file
//  except in compliance with the License. You may obtain a copy of the License at
//
//      http://www.apache.org/licenses/LICENSE-2.0
//
//  unless required by applicable law or agreed to in writing, software distributed under the
//  license is distributed on an "as is" basis, without warranties or conditions of any kind,
//  either express or implied. see the license for the specific language governing permissions
//  and limitations under the license.
//
/////////////////////////////////////////////////////////////////////////////////////////////////

#include "pagx/html/HTMLPage.h"
#include <algorithm>
#include <cctype>
#include <string>
#include "pagx/html/HTMLBuilder.h"
#include "pagx/html/HTMLStyleExtractor.h"
#include "pagx/html/HTMLWriter.h"
#include "pagx/html/d2c/D2CSourceMap.h"
#include "pagx/nodes/Font.h"
#include "pagx/utils/ExporterUtils.h"
#include "pagx/utils/StringParser.h"
#include "pagx/utils/Woff2FontGenerator.h"

namespace pagx {

//==============================================================================
// Coordinate rounding
//==============================================================================

// True when `text` carries `token` at `offset`, comparing ASCII case-insensitively: CSS function
// names are case-insensitive, so a hand-edited `URL(...)` must be recognised as a url token too.
static bool MatchesTokenIgnoreCase(const std::string& text, size_t offset, const char* token) {
  for (size_t i = 0; token[i] != '\0'; i++) {
    if (offset + i >= text.size() || std::tolower(static_cast<unsigned char>(text[offset + i])) !=
                                         std::tolower(static_cast<unsigned char>(token[i]))) {
      return false;
    }
  }
  return true;
}

// Copies one `url(...)` token verbatim and advances `i` past it, returning false when `i` is not at
// a url token. A url wraps an opaque payload — an embedded base64 data URI in particular — that the
// coordinate rounding below must never rewrite: a base64 run that happens to spell `<digits>px` (or
// a zero-prefixed length) would otherwise lose its unit or digits, leaving the browser an image it
// cannot decode. A token whose quote or `)` never closes has no end to find, and everything that
// follows it belongs to the payload, so it is copied to the end of the fragment as well.
static bool CopyUrlToken(const std::string& style, size_t& i, std::string& result) {
  constexpr size_t URL_PREFIX_LENGTH = 4;
  if (!MatchesTokenIgnoreCase(style, i, "url(")) {
    return false;
  }
  size_t end = i + URL_PREFIX_LENGTH;
  if (end < style.size() && (style[end] == '\'' || style[end] == '"')) {
    auto closingQuote = style.find(style[end], end + 1);
    if (closingQuote == std::string::npos) {
      result.append(style, i, style.size() - i);
      i = style.size();
      return true;
    }
    end = closingQuote + 1;
  }
  auto closingParen = style.find(')', end);
  if (closingParen == std::string::npos) {
    result.append(style, i, style.size() - i);
    i = style.size();
    return true;
  }
  result.append(style, i, closingParen + 1 - i);
  i = closingParen + 1;
  return true;
}

// Rounds every <number>px in a CSS style fragment to at most two decimal places. Matching on
// the `px` suffix keeps transform matrix components, color channels, rotation angles (deg),
// scale factors, and SVG path data untouched.
static std::string RoundPxInStyle(const std::string& style) {
  std::string result;
  result.reserve(style.size());
  size_t i = 0;
  while (i < style.size()) {
    if (CopyUrlToken(style, i, result)) {
      continue;
    }
    char c = style[i];
    bool isDigitStart = (c >= '0' && c <= '9') || c == '.';
    bool isSignedDigit = (c == '-' || c == '+') && i + 1 < style.size() &&
                         ((style[i + 1] >= '0' && style[i + 1] <= '9') || style[i + 1] == '.');
    if (!isDigitStart && !isSignedDigit) {
      result += c;
      i++;
      continue;
    }

    size_t numStart = i;
    size_t j = i;
    if (style[j] == '-' || style[j] == '+') {
      j++;
    }
    bool sawDigit = false;
    bool sawDot = false;
    while (j < style.size()) {
      char cj = style[j];
      if (cj >= '0' && cj <= '9') {
        sawDigit = true;
        j++;
      } else if (cj == '.' && !sawDot) {
        sawDot = true;
        j++;
      } else {
        break;
      }
    }

    if (!sawDigit || j + 1 >= style.size() || style[j] != 'p' || style[j + 1] != 'x') {
      result += style.substr(numStart, j - numStart);
      i = j;
      continue;
    }

    std::string numStr = style.substr(numStart, j - numStart);
    float value = static_cast<float>(std::atof(numStr.c_str()));
    auto rounded = CoordToString(value);
    result += rounded;
    if (rounded != "0") {
      result += "px";
    }
    i = j + 2;
  }
  return result;
}

// Walks the generated HTML, finds every `style="..."` attribute, and applies RoundPxInStyle
// to its contents. Leaves <script> bodies, SVG path data, transform matrix components, and
// every attribute other than style untouched.
static std::string RoundCoordinatesInHTML(const std::string& html) {
  std::string result;
  result.reserve(html.size());
  size_t pos = 0;
  while (pos < html.size()) {
    size_t stylePos = html.find("style=\"", pos);
    if (stylePos == std::string::npos) {
      result += html.substr(pos);
      break;
    }
    result += html.substr(pos, stylePos - pos);
    size_t valueStart = stylePos + 7;
    size_t valueEnd = html.find('"', valueStart);
    if (valueEnd == std::string::npos) {
      result += html.substr(stylePos);
      break;
    }
    std::string styleValue = html.substr(valueStart, valueEnd - valueStart);
    result += "style=\"";
    result += RoundPxInStyle(styleValue);
    result += "\"";
    pos = valueEnd + 1;
  }
  return result;
}

//==============================================================================
// ToHTML / ToFile
//==============================================================================

static std::string WrapAsHTMLDocument(const std::string& fragment, float width, float height) {
  auto w = CssFloatToString(width);
  auto h = CssFloatToString(height);
  std::string bodyStyle = "margin:0;padding:0;width:" + w + "px;height:" + h +
                          "px;overflow:auto;font-family:sans-serif";
  std::string viewportStyle =
      "position:relative;width:" + w + "px;height:" + h + "px;overflow:visible";
  std::string result = "<!DOCTYPE html>\n<html>\n<head>\n<meta charset=\"utf-8\">\n";
  result += "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">\n";
  // Keep the exported document at the composition's original size. Browsers expose the page
  // scrollbars when the viewport is smaller, while the HTML subset parser still sees absolute
  // body/canvas dimensions.
  result += "<style>\n";
  result += "html { margin:0;padding:0;min-width:" + w + "px;min-height:" + h + "px }\n";
  result += "body { " + bodyStyle + " }\n";
  result += "</style>\n</head>\n<body>\n";
  result += "<div data-pagx-viewport style=\"" + viewportStyle + "\">\n";
  result += fragment + "\n</div>\n";
  result += "</body>\n</html>\n";
  return result;
}

bool PrepareHTMLDocument(PAGXDocument& doc) {
  if (!doc.isLayoutApplied()) {
    doc.applyLayout();
  }
  return doc.isLayoutApplied() && !doc.hasUnresolvedImports();
}

std::string BuildHTML(PAGXDocument& doc, const d2c::Frame& frame, HTMLOutputMode mode,
                      const HTMLExportOptions& options, HTMLWriterContext& ctx) {
  ctx.pageRoot = frame.layer;
  ctx.pageOrigin = {frame.bounds.x, frame.bounds.y};
  ctx.docWidth = frame.bounds.width;
  ctx.docHeight = frame.bounds.height;
  ctx.rasterScale = std::clamp(options.rasterScale, 0.01f, 4.0f);

  // Pre-pass: for every compatible PlusDarker Layer, render a cropped backdrop PNG with the layer
  // temporarily hidden. The resulting base64 data URLs are consumed by writeLayer below to emit an
  // SVG filter (feImage + feComposite arithmetic) that matches tgfx PlusDarker pixel-for-pixel.
  HTMLPlusDarkerRenderer::RenderAll(doc, &ctx, ctx.plusDarkerBackdrops);

  // Pre-pass: build WOFF2 fonts for embedded vector fonts. Each Font resource that contains
  // only vector glyphs (Glyph.path, no Glyph.image) is converted to a minimal OpenType-CFF
  // font compressed as WOFF2. The resulting files are written through ctx.writeResource to the
  // fonts/ directory and registered in ctx.woff2Fonts so writeEmbeddedShapeGlyphs can emit
  // <span> with @font-face instead of SVG <path> elements.
  std::string fontFaceRules;
  for (auto& nodePtr : doc.nodes) {
    if (nodePtr->nodeType() != NodeType::Font) {
      continue;
    }
    auto* font = static_cast<Font*>(nodePtr.get());
    if (font->glyphs.empty() || !font->glyphs[0]) {
      continue;
    }
    // Both vector (path) and bitmap (image) fonts are supported.
    if (!font->glyphs[0]->path && !font->glyphs[0]->image) {
      continue;
    }
    std::string fontId = ctx.nextId("f");
    auto result = BuildWoff2FromFont(font, fontId);
    if (result.woff2Data.empty()) {
      continue;
    }
    std::string filename = "font_" + fontId + ".woff2";
    result.relativeUrl = ctx.staticImgUrlPrefix + "fonts/" + filename;
    std::string error;
    if (!ctx.writeResource("fonts/" + filename, result.woff2Data.data(), result.woff2Data.size(),
                           &error)) {
      // Skip the font so the generated HTML never references a resource that was not written.
      // In ToData mode this also avoids dangling URLs to missing ZIP entries.
      continue;
    }
    fontFaceRules += "@font-face{font-family:'" + EscapeCssFontFamily(result.familyName) +
                     "';src:url('" + result.relativeUrl + "') format('woff2')}\n";
    ctx.woff2Fonts[font] = std::move(result);
  }

  HTMLBuilder html(0, 4096);
  HTMLBuilder defs(2, 4096);
  HTMLWriter writer(&defs, &ctx);

  // Root div
  std::string rootStyle = "position:relative;width:" + CssFloatToString(ctx.docWidth) +
                          "px;height:" + CssFloatToString(ctx.docHeight) + "px;overflow:hidden";
  html.openTag("div");
  html.addAttr("data-pagx-version", "1.0");
  html.addAttr("style", rootStyle);
  html.closeTagStart();

  // Render layers into body content
  HTMLBuilder body(1, 4096);
  CollectMaskReferenceLayers(doc, &writer.maskReferenceLayers);
  if (frame.layer) {
    writer.writeLayer(body, frame.layer);
  } else {
    for (auto* layer : doc.layers) {
      // A layer referenced as another layer's mask is a clip shape, not content. Importers keep it
      // visible for downstream consumers, so the visibility check alone cannot skip it.
      if (writer.maskReferenceLayers.count(layer) != 0) {
        continue;
      }
      writer.writeLayer(body, layer);
    }
  }

  // Insert @font-face rules for embedded WOFF2 fonts
  if (!fontFaceRules.empty()) {
    html.openTag("style");
    html.closeTagStart();
    html.addRawContent(fontFaceRules);
    html.closeTag();  // </style>
  }

  // Insert SVG defs if any
  std::string defsStr = defs.release();
  if (!defsStr.empty()) {
    html.openTag("svg");
    html.addAttr("style", "position:absolute;width:0;height:0;overflow:hidden");
    html.closeTagStart();
    html.openTag("defs");
    html.closeTagStart();
    html.addRawContent(defsStr);
    html.closeTag();  // </defs>
    html.closeTag();  // </svg>
  }

  html.addRawContent(body.release());
  if (ctx.sources) html.addRawContent(ctx.sources->html());

  html.closeTag();  // </div>

  std::string nativeHTML = RoundCoordinatesInHTML(html.release());

  if (options.extractStyleSheet) {
    nativeHTML = HTMLStyleExtractor::Extract(nativeHTML);
  }

  std::string result = nativeHTML;

  if (mode == HTMLOutputMode::FullDocument) {
    result = WrapAsHTMLDocument(result, ctx.docWidth, ctx.docHeight);
  }

  return result;
}

}  // namespace pagx
