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

#pragma once

#include <filesystem>
#include <map>
#include <optional>
#include <unordered_set>
#include "pagx/HTMLD2COptions.h"
#include "pagx/PAGXDocument.h"

namespace pagx {
class Image;

// Supplies external bytes to layout, native rasterization and both resource sinks for one export.
class HTMLResourceLocator {
 public:
  HTMLResourceLocator(PAGXDocument& document, const HTMLD2COptions& options)
      : document(document), options(options) {}
  ~HTMLResourceLocator();
  void prepare();
  std::filesystem::path pathFor(const std::string& source);
  bool supplied(const Image* image) const { return bound.count(const_cast<Image*>(image)) != 0; }

 private:
  PAGXDocument& document;
  const HTMLD2COptions& options;
  std::optional<std::map<std::string, std::filesystem::path>> hashes;
  std::unordered_set<Image*> bound;
};
}  // namespace pagx
