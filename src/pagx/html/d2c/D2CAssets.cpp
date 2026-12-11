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

#include <algorithm>
#include <cctype>
#include "pagx/html/HTMLWriter.h"
#include "pagx/html/HTMLResourceLocator.h"
#include "pagx/html/d2c/D2CEmitter.h"
#include "pagx/nodes/Image.h"
#include "pagx/utils/Base64.h"
#include "pagx/utils/ImageMime.h"
#include "tgfx/core/Data.h"

namespace pagx::d2c {
namespace fs = std::filesystem;
std::string URLSegment(const std::string& value) {
  constexpr char hex[] = "0123456789ABCDEF";
  std::string out;
  for (unsigned char c : value) {
    if ((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' ||
        c == '_' || c == '.' || c == '~')
      out += static_cast<char>(c);
    else {
      out += '%';
      out += hex[c >> 4];
      out += hex[c & 15];
    }
  }
  return out;
}
std::string Assets::resolve(const Image* image) {
  if (!image || !error.empty()) return {};
  auto [it, inserted] = images.emplace(image, "");
  if (!inserted) return it->second;
  auto& url = it->second;
  if (image->data && !context.resources->supplied(image)) {
    url = GetImageSrc(image, &context);
    error = context.zipWriteError;
    return url;
  }
  auto& src = image->filePath;
  if (src.empty()) return {};
  auto cached = paths.find(src);
  if (cached != paths.end()) return url = cached->second;
  auto write = [&](const uint8_t* bytes, size_t size) {
    url = context.writeImageAsset(image, bytes, size, &error);
  };
  if (image->data) {
    write(image->data->bytes(), image->data->size());
  } else if (src.rfind("data:", 0) == 0) {
    if (auto data = DecodeBase64DataURI(src)) write(data->bytes(), data->size());
  } else {
    auto path = context.resources->pathFor(src);
    std::error_code ec;
    if (!path.empty() && fs::is_regular_file(path, ec)) {
      auto data = tgfx::Data::MakeFromFile(path.string());
      if (data) write(data->bytes(), data->size());
      else
        error = "unable to read image " + path.string();
    }
  }
  paths.emplace(src, url);
  return url;
}
}  // namespace pagx::d2c
