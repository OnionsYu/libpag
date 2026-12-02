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

#include <iostream>
#include "SubsetExport.h"

void CheckNativeCore(const std::string& directory);

int main(int argc, char** argv) {
  if (argc != 3) {
    std::cerr << "Usage: photoshop-pagx-check scene.subset.html output.pagx\n"
                 "       photoshop-pagx-check --check-core test-directory\n";
    return 2;
  }
  try {
    if (std::string(argv[1]) == "--check-core") {
      CheckNativeCore(argv[2]);
      return 0;
    }
    for (const auto& warning : ps_export::ExportSubset(argv[1], argv[2])) {
      std::cerr << warning << "\n";
    }
    return 0;
  } catch (const std::exception& error) {
    std::cerr << error.what() << "\n";
    return 1;
  }
}
