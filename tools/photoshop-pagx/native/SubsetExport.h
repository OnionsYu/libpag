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

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

namespace ps_export {

bool SupportsSVG(const uint8_t* bytes, size_t size);
std::string CombinePaths(const std::string& operands);

// The input XHTML and its assets/ directory belong to a single export job.
std::vector<std::string> ExportSubset(const std::string& subsetPath, const std::string& outputPath);
void PublishDocument(const std::string& outputPath, const std::string& content);

struct PixelBuffer {
  const uint8_t* bytes;
  size_t length;
  int32_t width;
  int32_t height;
  int32_t components;
};

void SavePixels(const std::string& path, const PixelBuffer& pixels);
std::string PixelsToDataURI(const PixelBuffer& pixels);

}  // namespace ps_export
