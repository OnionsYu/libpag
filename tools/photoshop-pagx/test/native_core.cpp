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

#include <array>
#include <filesystem>
#include <stdexcept>
#include <string>
#include "../native/SubsetExport.h"
#include "pagx/svg/SVGPathParser.h"
#include "pagx/utils/Base64.h"
#include "renderer/ToTGFX.h"
#include "tgfx/core/ImageCodec.h"

namespace {
void Check(bool condition, const std::string& description) {
  if (!condition) {
    throw std::runtime_error(description);
  }
}

void CheckSVG() {
  const std::string rect = "<rect class='tile' width='8' height='8'/>";
  const auto supports = [](const std::string& content) {
    auto svg = "<svg width='8' height='8'>" + content + "</svg>";
    return ps_export::SupportsSVG(reinterpret_cast<const uint8_t*>(svg.data()), svg.size());
  };
  Check(supports("<metadata><ignored/></metadata><style>.tile {fill:red}</style>" + rect),
        "Metadata and root-level class rules should allow editable SVG");
  Check(supports("<defs><style>.tile {fill:blue}</style></defs>" + rect),
        "Class rules inside defs should allow editable SVG");
  Check(supports("<defs><linearGradient id='g'><stop stop-color='red'/></linearGradient></defs>"
                 "<rect width='8' height='8' fill='url(#g)'/>"),
        "Local gradient should allow editable SVG");
  for (auto content : {"<filter/>", "<g><style>.tile {fill:red}</style></g>",
                       "<style>rect {fill:red}</style>", "<style>.tile {fill:url(tile.svg)}</style>",
                       "<use href=''/>", "<image href='layer.png'/>",
                       "<rect fill='url(#a) url(other.svg#b)'/>"}) {
    Check(!supports(content + rect), std::string("Unsupported SVG accepted: ") + content);
  }
  Check(supports("<defs><rect id='tile' width='8' height='8'/></defs><use href='#tile'/>"),
        "An SVG symbol instance should resolve its local reference");
  Check(!supports("<defs><mask id='m'><circle r='2' mask='url(#m)'/></mask></defs>"
                  "<rect width='8' height='8' mask='url(#m)'/>"),
        "A cyclic mask reference should require rasterization");
  Check(!supports("<text x='0' y='7' font-family='PAGXMissingFontF43DE5A0'>A</text>"),
        "Unresolvable text font should require rasterization");
  const std::string nonSVG = "<html/>";
  Check(!ps_export::SupportsSVG(reinterpret_cast<const uint8_t*>(nonSVG.data()), nonSVG.size()),
        "Non-SVG root accepted");
}

void CheckPaths() {
  const std::string first = "union nonzero M0 0 H4 V4 H0 Z\n";
  const std::string second = " evenodd M2 0 H6 V4 H2 Z";
  const auto combine = [&](const std::string& operation) {
    auto result = ps_export::CombinePaths(first + operation + second);
    return pagx::ToTGFX(pagx::PathDataFromSVGString(result));
  };
  struct Case {
    const char* operation;
    std::array<bool, 3> expected;
  };
  for (const Case& c : {Case{"union", {true, true, true}}, Case{"intersect", {false, true, false}},
                        Case{"difference", {true, false, false}}, Case{"xor", {true, false, true}}}) {
    auto path = combine(c.operation);
    std::array<bool, 3> inside = {path.contains(1, 2), path.contains(3, 2), path.contains(5, 2)};
    Check(inside == c.expected, std::string("Wrong geometry for ") + c.operation);
  }
  auto donut = ps_export::CombinePaths("union evenodd M0 0 H8 V8 H0 Z M2 2 H6 V6 H2 Z");
  auto outline = pagx::ToTGFX(pagx::PathDataFromSVGString(donut));
  Check(outline.contains(1, 1) && !outline.contains(4, 4), "Even-odd contour lost its hole");

  try {
    combine("unknown");
  } catch (const std::runtime_error& error) {
    Check(std::string(error.what()) == "Invalid compound path operation", error.what());
    return;
  }
  throw std::runtime_error("Unknown path operation accepted");
}

void CheckPixels(const std::string& directory) {
  const std::array<uint8_t, 6> rgb = {255, 0, 0, 0, 255, 0};
  const std::array<uint8_t, 8> opaque = {255, 0, 0, 255, 0, 255, 0, 255};
  const std::array<uint8_t, 8> rgba = {255, 0, 0, 128, 0, 255, 0, 255};
  auto info = tgfx::ImageInfo::Make(2, 1, tgfx::ColorType::RGBA_8888,
                                    tgfx::AlphaType::Unpremultiplied);
  std::array<uint8_t, 8> decoded = {};
  auto path = (std::filesystem::u8path(directory) / "rgb.png").u8string();
  ps_export::SavePixels(path, {rgb.data(), rgb.size(), 2, 1, 3});
  auto file = tgfx::ImageCodec::MakeFrom(path);
  Check(file && file->width() == 2 && file->height() == 1 &&
            file->readPixels(info, decoded.data()) && decoded == opaque,
        "RGB file should round trip with opaque alpha");

  auto uri = ps_export::PixelsToDataURI({rgba.data(), rgba.size(), 2, 1, 4});
  Check(uri.rfind("data:image/png;base64,", 0) == 0, "Missing PNG data URI prefix");
  auto bytes = pagx::DecodeBase64DataURI(uri);
  Check(bytes != nullptr, "Could not decode the data URI");
  auto image = tgfx::ImageCodec::MakeFrom(tgfx::Data::MakeWithCopy(bytes->bytes(), bytes->size()));
  Check(image && image->readPixels(info, decoded.data()) && decoded == rgba,
        "RGBA data URI should preserve alpha");

  using ps_export::PixelBuffer;
  for (auto invalid : {PixelBuffer{nullptr, 6, 2, 1, 3}, PixelBuffer{rgb.data(), 6, 0, 1, 3},
                       PixelBuffer{rgb.data(), 6, 2, -1, 3}, PixelBuffer{rgb.data(), 6, 2, 1, 2},
                       PixelBuffer{rgb.data(), 5, 2, 1, 3}}) {
    try {
      ps_export::PixelsToDataURI(invalid);
    } catch (const std::runtime_error& error) {
      Check(std::string(error.what()) == "Invalid sRGB 8-bit pixel buffer", error.what());
      continue;
    }
    throw std::runtime_error("Invalid pixel buffer accepted");
  }
}
}  // namespace

void CheckNativeCore(const std::string& directory) {
  CheckSVG();
  CheckPaths();
  CheckPixels(directory);
}
