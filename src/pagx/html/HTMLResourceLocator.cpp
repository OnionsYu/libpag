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

#include "pagx/html/HTMLResourceLocator.h"
#include <algorithm>
#include <set>
#include "pagx/nodes/Image.h"
#include "pagx/nodes/Layer.h"
#include "pagx/utils/ImageMime.h"
#include "tgfx/core/Data.h"

namespace pagx {
namespace fs = std::filesystem;
namespace {
std::string Lower(std::string value) {
  for (char& c : value)
    if (c >= 'A' && c <= 'Z') c = static_cast<char>(c - 'A' + 'a');
  return value;
}
}  // namespace
std::string StableId(std::string_view value) {
  uint64_t hash = 14695981039346656037ULL;
  for (unsigned char c : value) {
    hash ^= c;
    hash *= 1099511628211ULL;
  }
  return std::to_string(hash);
}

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

fs::path HTMLResourceLocator::pathFor(const std::string& source) {
  if (source.rfind("hash:", 0) == 0) {
    auto fragment = source.find('#', 5);
    auto hash = Lower(source.substr(5, fragment == std::string::npos ? fragment : fragment - 5));
    if (options.assetsDirectory.empty() || hash.size() < 6 ||
        hash.find_first_not_of("0123456789abcdef") != std::string::npos)
      return {};
    if (fragment != std::string::npos) hash += source.substr(fragment);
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
        if (extensions.count(Lower(path.extension().string()))) {
          auto key = path.stem().string();
          auto suffix = key.find('#');
          auto digest = Lower(key.substr(0, suffix));
          if (suffix != std::string::npos) digest += key.substr(suffix);
          hashes->emplace(std::move(digest), path);
        }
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

void HTMLResourceLocator::prepare() {
  if (options.assetsDirectory.empty() && options.sourceDirectory.empty()) return;
  std::vector<PAGXDocument*> pending = {&document};
  std::unordered_set<PAGXDocument*> seen;
  std::map<fs::path, std::shared_ptr<Data>> files;
  while (!pending.empty()) {
    auto* doc = pending.back();
    pending.pop_back();
    if (!seen.insert(doc).second) continue;
    for (const auto& node : doc->nodes) {
      if (node->nodeType() == NodeType::Layer) {
        auto* layer = static_cast<Layer*>(node.get());
        if (layer->externalDoc) pending.push_back(layer->externalDoc.get());
      }
      if (node->nodeType() != NodeType::Image) continue;
      auto* image = static_cast<Image*>(node.get());
      if (image->data || image->filePath.empty()) continue;
      auto path = pathFor(image->filePath);
      if (path.empty()) continue;
      auto [entry, inserted] = files.emplace(path, nullptr);
      if (inserted) {
        auto data = tgfx::Data::MakeFromFile(path.string());
        if (data && DetectImageMime(data->bytes(), data->size()))
          entry->second = Data::MakeWithCopy(data->bytes(), data->size());
      }
      if (entry->second) {
        bound.push_back(image);
        image->data = entry->second;
      }
    }
  }
  if (!bound.empty() && document.isLayoutApplied()) document.applyLayout();
}

HTMLResourceLocator::~HTMLResourceLocator() {
  for (auto* image : bound) image->data.reset();
  if (!bound.empty() && document.isLayoutApplied()) document.applyLayout();
}
}  // namespace pagx
