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
#include "pagx/html/d2c/D2CEmitter.h"
#include "pagx/nodes/Image.h"
#include "pagx/utils/Base64.h"
#include "pagx/utils/ImageMime.h"
#include "tgfx/core/Data.h"

namespace pagx::d2c {
namespace fs = std::filesystem;
namespace {
std::string Lower(std::string value) {
  for (char& c : value)
    if (c >= 'A' && c <= 'Z') c = static_cast<char>(c - 'A' + 'a');
  return value;
}
}  // namespace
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
fs::path Assets::pathFor(const std::string& source) {
  if (source.rfind("hash:", 0) == 0) {
    auto hash = Lower(source.substr(5));
    if (options.assetsDirectory.empty() || hash.size() < 6 ||
        hash.find_first_not_of("0123456789abcdef") != std::string::npos)
      return {};
    if (!hashes) {
      hashes.emplace();
      std::error_code ec;
      std::set<fs::path> entries;
      for (fs::directory_iterator it(options.assetsDirectory, ec), end; !ec && it != end;
           it.increment(ec)) {
        if (it->is_regular_file(ec)) entries.insert(it->path());
      }
      static const std::set<std::string> extensions = {".png",  ".jpg",  ".jpeg", ".gif",
                                                       ".webp", ".avif", ".svg"};
      for (auto& path : entries)
        if (extensions.count(Lower(path.extension().string())))
          hashes->emplace(Lower(path.stem().string()), path);
    }
    auto it = hashes->find(hash);
    return it == hashes->end() ? fs::path{} : it->second;
  }
  fs::path path(source);
  if (path.is_absolute()) return path;
  if (source.find(':') != std::string::npos || source.find('\\') != std::string::npos ||
      std::find(path.begin(), path.end(), fs::path("..")) != path.end())
    return {};
  return fs::path(options.sourceDirectory) / path;
}
std::string Assets::resolve(const Image* image) {
  if (!image || !error.empty()) return {};
  auto [it, inserted] = images.emplace(image, "");
  if (!inserted) return it->second;
  auto& url = it->second;
  if (image->data) {
    url = GetImageSrc(image, &context);
    error = context.zipWriteError;
    return url;
  }
  auto& src = image->filePath;
  if (src.empty()) return {};
  auto cached = paths.find(src);
  if (cached != paths.end()) return url = cached->second;
  auto write = [&](const uint8_t* bytes, size_t size) {
    auto mime = DetectImageMime(bytes, size);
    if (!mime) return;
    std::string_view content(reinterpret_cast<const char*>(bytes), size);
    auto stem = context.zipWriter ? context.nextId("img") : "img-" + StableId(content);
    auto filename = stem + "." + ImageMimeToExtension(mime);
    bool ok = context.zipWriter
                  ? context.writeResource(filename, bytes, size, &error)
                  : Publish(fs::path(context.staticImgDir) / filename, content, &error);
    if (ok) url = context.staticImgUrlPrefix + filename;
    else if (error.empty())
      error = "could not write image " + filename;
  };
  if (src.rfind("data:", 0) == 0) {
    if (auto data = DecodeBase64DataURI(src)) write(data->bytes(), data->size());
  } else {
    auto path = pathFor(src);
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
