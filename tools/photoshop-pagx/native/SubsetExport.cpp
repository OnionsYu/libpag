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

#include "SubsetExport.h"
#include <algorithm>
#include <filesystem>
#include <fstream>
#include <stdexcept>
#include <sstream>
#include <unordered_map>
#include <unordered_set>
#ifdef _WIN32
#include <windows.h>
#else
#include <unistd.h>
#endif
#include "pagx/HTMLImporter.h"
#include "pagx/PAGXExporter.h"
#include "pagx/SVGImporter.h"
#include "pagx/nodes/Composition.h"
#include "pagx/svg/SVGCssRules.h"
#include "pagx/svg/SVGPathParser.h"
#include "pagx/utils/ImageFormatUtils.h"
#include "pagx/utils/ImageMime.h"
#include "pagx/utils/ImportLayerContents.h"
#include "pagx/xml/XMLDOM.h"
#include "renderer/ToTGFX.h"
#include "tgfx/core/ImageCodec.h"
#include "tgfx/core/Pixmap.h"

namespace ps_export {
namespace fs = std::filesystem;

static bool HasExternalPaintURL(const std::string& value) {
  for (size_t pos = value.find("url("); pos != std::string::npos; pos = value.find("url(", pos)) {
    pos = value.find_first_not_of(" \t\r\n\"'", pos + 4);
    if (pos == std::string::npos || value[pos] != '#') return true;
  }
  return false;
}

// PSD smart objects may carry Illustrator, PDF, or SVG source. Accept self-contained static
// SVG features which the vector importer understands before committing to an editable master.
bool SupportsSVG(const uint8_t* bytes, size_t size) {
  auto dom = pagx::XMLDOM::Make(bytes, size);
  auto root = dom ? dom->getRootNode() : nullptr;
  if (!root || root->name != "svg") return false;
  static const std::unordered_set<std::string> elements = {
      "svg",     "g",       "defs",     "title",          "desc",
      "rect",    "ellipse", "circle",   "line",           "polyline",
      "polygon", "path",    "use",      "linearGradient", "radialGradient",
      "stop",    "pattern", "image",    "clipPath",       "mask",
      "text",    "tspan",   "textPath", "marker",         "symbol",
      "style"};
  // The native SVG cascade reads class declarations directly under the root and its defs.
  std::unordered_set<const pagx::DOMNode*> styles;
  for (auto child = root->getFirstChild(); child; child = child->getNextSibling()) {
    if (child->name == "style") styles.insert(child.get());
    if (child->name == "defs") {
      for (auto style = child->getFirstChild("style"); style;
           style = style->getNextSibling("style"))
        styles.insert(style.get());
    }
  }
  std::vector<const pagx::DOMNode*> pending = {root.get()};
  while (!pending.empty()) {
    auto node = pending.back();
    pending.pop_back();
    if (node->type != pagx::DOMNodeType::Element) continue;
    if (node->name == "metadata") continue;
    if (elements.count(node->name) == 0) return false;
    if (node->name == "style") {
      if (styles.count(node) == 0) return false;
      auto css = node->getFirstChild();
      std::unordered_map<std::string, std::string> rules;
      if (css && (css->type != pagx::DOMNodeType::Text || css->getNextSibling() ||
                  HasExternalPaintURL(css->name) || !pagx::ParseSvgClassRules(css->name, &rules)))
        return false;
    }
    for (const auto& attr : node->attributes) {
      if (HasExternalPaintURL(attr.value)) return false;
      if (attr.name == "href" || attr.name == "xlink:href") {
        if (attr.value.empty() ||
            (attr.value[0] != '#' &&
             !(node->name == "image" && attr.value.compare(0, 11, "data:image/") == 0)))
          return false;
      }
    }
    for (auto child = node->getFirstChild(); child; child = child->getNextSibling()) {
      pending.push_back(child.get());
    }
  }
  auto svg =
      pagx::SVGImporter::ParseString(std::string(reinterpret_cast<const char*>(bytes), size));
  if (!svg || !svg->errors.empty() || !svg->getExternalFilePaths().empty() ||
      svg->hasUnresolvedImports())
    return false;
  for (const auto& font : svg->getRequiredFonts()) {
    if (!svg->fontConfig().registerSystemFont(font)) return false;
  }
  return !svg->layers.empty();
}

// Produce the browser path from the same ordered operands carried by the editable SVG.
std::string CombinePaths(const std::string& operands) {
  std::istringstream lines(operands);
  std::string line;
  tgfx::Path result;
  while (std::getline(lines, line)) {
    std::istringstream fields(line);
    std::string mode, rule, data;
    fields >> mode >> rule;
    std::getline(fields, data);
    auto path = pagx::ToTGFX(pagx::PathDataFromSVGString(data));
    path.setFillType(rule == "evenodd" ? tgfx::PathFillType::EvenOdd : tgfx::PathFillType::Winding);
    static const std::unordered_map<std::string, tgfx::PathOp> operations = {
        {"union", tgfx::PathOp::Union}, {"difference", tgfx::PathOp::Difference},
        {"intersect", tgfx::PathOp::Intersect}, {"xor", tgfx::PathOp::XOR}};
    auto op = operations.find(mode);
    if (op == operations.end() || !result.addPath(path, op->second)) {
      throw std::runtime_error("Invalid compound path operation");
    }
  }
  if (!result.toWinding()) throw std::runtime_error("Could not resolve compound fill rule");
  auto data = pagx::PathDataFromSVGString("");
  pagx::AppendPathDataFromTGFX(&data, result);
  return pagx::PathDataToSVGString(data);
}

static void ExpandVectors(pagx::PAGXDocument* document, pagx::Layer* layer) {
  auto& directive = layer->importDirective;
  if (!directive.source.empty()) {
    throw std::runtime_error("Expected an inline vector at " + layer->id);
  }
  if (!directive.content.empty()) {
    pagx::SVGImporter::Options options;
    options.targetWidth = layer->width;
    options.targetHeight = layer->height;
    auto svg = pagx::SVGImporter::ParseString(directive.content, options);
    if (!svg || !svg->errors.empty()) {
      throw std::runtime_error("Could not expand vector at " + layer->id +
                               (svg && !svg->errors.empty() ? ": " + svg->errors.front() : ""));
    }
    pagx::AdoptImportContents(document, layer, svg.get(), "inline svg");
  }
  for (auto* child : layer->children) {
    ExpandVectors(document, child);
  }
}

static void EmbedImages(pagx::PAGXDocument* document, const fs::path& assets) {
  std::unordered_map<std::string, std::shared_ptr<pagx::Data>> files;
  for (const auto& source : document->getExternalFilePaths()) {
    auto path = fs::weakly_canonical(fs::u8path(source));
    if (path.parent_path() != assets || path.extension() != ".png") {
      throw std::runtime_error("Unexpected image reference: " + source);
    }
    std::ifstream input(path, std::ios::binary | std::ios::ate);
    auto length = input.tellg();
    if (length <= 0) {
      throw std::runtime_error("Missing image: " + path.filename().u8string());
    }
    auto bytes = std::make_unique<uint8_t[]>(static_cast<size_t>(length));
    input.seekg(0);
    int width = 0;
    int height = 0;
    if (!input.read(reinterpret_cast<char*>(bytes.get()), length) ||
        !pagx::GetPNGDimensions(bytes.get(), static_cast<size_t>(length), &width, &height)) {
      throw std::runtime_error("Invalid PNG: " + path.filename().u8string());
    }
    files[source] = pagx::Data::MakeAdopt(bytes.release(), static_cast<size_t>(length));
  }
  document->loadFileDataMap(files);
  if (!document->getExternalFilePaths().empty()) {
    throw std::runtime_error("An image could not be embedded");
  }
}

// The temporary and destination are on the same volume. Concurrent exports never share a temp file.
void PublishDocument(const std::string& outputPath, const std::string& content) {
  auto output = fs::absolute(fs::u8path(outputPath));
#ifdef _WIN32
  wchar_t name[MAX_PATH] = {};
  if (!GetTempFileNameW(output.parent_path().c_str(), L"pgx", 0, name)) {
    throw std::runtime_error("Could not create a temporary output file");
  }
  fs::path temporary(name);
#else
  std::string name = (output.parent_path() / ".pagx-XXXXXX").string();
  int fd = mkstemp(name.data());
  if (fd < 0) {
    throw std::runtime_error("Could not create a temporary output file");
  }
  close(fd);
  fs::path temporary(name);
#endif
  try {
    std::ofstream stream;
    stream.exceptions(std::ios::failbit | std::ios::badbit);
    stream.open(temporary, std::ios::binary | std::ios::trunc);
    stream.write(content.data(), static_cast<std::streamsize>(content.size()));
    stream.close();
#ifdef _WIN32
    if (!MoveFileExW(temporary.c_str(), output.c_str(),
                     MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH)) {
      throw std::runtime_error("Could not replace the destination file");
    }
#else
    fs::rename(temporary, output);
#endif
  } catch (...) {
    std::error_code ignored;
    fs::remove(temporary, ignored);
    throw;
  }
}

std::vector<std::string> ExportSubset(const std::string& subsetPath,
                                      const std::string& outputPath) {
  pagx::HTMLImporter::Options options;
  options.inferFlexFromAbsolute = false;
  auto document = pagx::HTMLImporter::Parse(subsetPath, options);
  if (!document) {
    throw std::runtime_error("Invalid subHTML document");
  }
  for (auto* layer : document->layers) {
    ExpandVectors(document.get(), layer);
  }
  // Expanding an inline SVG may append nodes to the document.
  std::vector<pagx::Composition*> sources;
  for (const auto& node : document->nodes) {
    if (node->nodeType() == pagx::NodeType::Composition) sources.push_back(static_cast<pagx::Composition*>(node.get()));
  }
  for (auto* comp : sources) {
    for (auto* layer : comp->layers) ExpandVectors(document.get(), layer);
  }
  auto base = fs::absolute(fs::u8path(subsetPath)).parent_path();
  EmbedImages(document.get(), fs::weakly_canonical(base / "assets"));
  auto fonts = document->getRequiredFonts();
  for (const auto& font : fonts) {
    if (!document->fontConfig().registerSystemFont(font)) {
      document->errors.push_back("Font unavailable: " + font.fontFamily + " " + font.fontStyle);
    }
  }
  if (!fonts.empty()) {
    document->applyLayout();
    if (!document->embed()) {
      throw std::runtime_error("Could not embed text glyphs");
    }
  }
  auto xml = pagx::PAGXExporter::ToXML(*document);
  if (xml.empty() || document->hasUnresolvedImports()) {
    throw std::runtime_error("Incomplete PAGX document");
  }
  PublishDocument(outputPath, xml);
  return document->errors;
}

static std::shared_ptr<tgfx::Data> EncodePNG(const PixelBuffer& pixels) {
  auto [bytes, length, width, height, components] = pixels;
  if (!bytes || width <= 0 || height <= 0 || (components != 3 && components != 4) ||
      static_cast<uint64_t>(width) * height * components != length) {
    throw std::runtime_error("Invalid sRGB 8-bit pixel buffer");
  }
  std::vector<uint8_t> rgba;
  if (components == 3) {
    rgba.resize(length / 3 * 4);
    for (size_t src = 0, dst = 0; src < length; src += 3, dst += 4) {
      std::copy_n(bytes + src, 3, rgba.data() + dst);
      rgba[dst + 3] = 255;
    }
    bytes = rgba.data();
  }
  auto info = tgfx::ImageInfo::Make(width, height, tgfx::ColorType::RGBA_8888,
                                    tgfx::AlphaType::Unpremultiplied);
  auto png = tgfx::ImageCodec::Encode(tgfx::Pixmap(info, bytes), tgfx::EncodedFormat::PNG, 100);
  if (!png) {
    throw std::runtime_error("Could not encode Photoshop pixels to PNG");
  }
  return png;
}

std::string PixelsToDataURI(const PixelBuffer& pixels) {
  auto png = EncodePNG(pixels);
  return pagx::ImageDataUri(png->bytes(), png->size());
}

void SavePixels(const std::string& path, const PixelBuffer& pixels) {
  auto png = EncodePNG(pixels);
  std::ofstream stream;
  stream.exceptions(std::ios::failbit | std::ios::badbit);
  stream.open(fs::u8path(path), std::ios::binary | std::ios::trunc);
  stream.write(static_cast<const char*>(png->data()), static_cast<std::streamsize>(png->size()));
  stream.close();
}

}  // namespace ps_export
