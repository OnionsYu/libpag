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

#include <UxpAddon.h>
#include <filesystem>
#include <stdexcept>
#include "SubsetExport.h"
#include "pagx/FontConfig.h"

namespace {
void Require(addon_status status) {
  if (status != addon_ok) {
    throw std::runtime_error("Invalid UXP addon argument");
  }
}

std::string ReadString(addon_env env, addon_value value) {
  size_t length = 0;
  Require(UxpAddonApis.uxp_addon_get_value_string_utf8(env, value, nullptr, 0, &length));
  std::string text(length + 1, '\0');
  Require(
      UxpAddonApis.uxp_addon_get_value_string_utf8(env, value, text.data(), text.size(), &length));
  text.resize(length);
  return text;
}

addon_value ExportSubset(addon_env env, addon_callback_info info) {
  try {
    addon_value args[2] = {};
    size_t argc = 2;
    Require(UxpAddonApis.uxp_addon_get_cb_info(env, info, &argc, args, nullptr, nullptr));
    if (argc != 2) throw std::runtime_error("Expected the subHTML and destination paths");
    auto warnings = ps_export::ExportSubset(ReadString(env, args[0]), ReadString(env, args[1]));
    addon_value array = nullptr;
    Require(UxpAddonApis.uxp_addon_create_array_with_length(env, warnings.size(), &array));
    for (size_t i = 0; i < warnings.size(); ++i) {
      addon_value string = nullptr;
      Require(UxpAddonApis.uxp_addon_create_string_utf8(env, warnings[i].data(), warnings[i].size(),
                                                        &string));
      Require(UxpAddonApis.uxp_addon_set_element(env, array, static_cast<uint32_t>(i), string));
    }
    return array;
  } catch (const std::exception& e) {
    UxpAddonApis.uxp_addon_throw_error(env, nullptr, e.what());
    return nullptr;
  }
}

addon_value SavePixels(addon_env env, addon_callback_info info) {
  try {
    addon_value args[5] = {};
    size_t argc = 5;
    Require(UxpAddonApis.uxp_addon_get_cb_info(env, info, &argc, args, nullptr, nullptr));
    if (argc != 5)
      throw std::runtime_error("Expected a path, pixel buffer, width, height and component count");
    void* buffer = nullptr;
    size_t length = 0;
    Require(UxpAddonApis.uxp_addon_get_arraybuffer_info(env, args[1], &buffer, &length));
    int32_t width = 0, height = 0, components = 0;
    Require(UxpAddonApis.uxp_addon_get_value_int32(env, args[2], &width));
    Require(UxpAddonApis.uxp_addon_get_value_int32(env, args[3], &height));
    Require(UxpAddonApis.uxp_addon_get_value_int32(env, args[4], &components));
    ps_export::SavePixels(ReadString(env, args[0]), static_cast<uint8_t*>(buffer), length, width,
                          height, components);
    addon_value result = nullptr;
    Require(UxpAddonApis.uxp_addon_get_undefined(env, &result));
    return result;
  } catch (const std::exception& e) {
    UxpAddonApis.uxp_addon_throw_error(env, nullptr, e.what());
    return nullptr;
  }
}

addon_value HasFont(addon_env env, addon_callback_info info) {
  try {
    addon_value args[2] = {};
    size_t argc = 2;
    Require(UxpAddonApis.uxp_addon_get_cb_info(env, info, &argc, args, nullptr, nullptr));
    if (argc != 2) throw std::runtime_error("Expected a font family and style");
    pagx::FontConfig fonts;
    bool found = fonts.registerSystemFont(ReadString(env, args[0]), ReadString(env, args[1]));
    addon_value result = nullptr;
    Require(UxpAddonApis.uxp_addon_get_boolean(env, found, &result));
    return result;
  } catch (const std::exception& e) {
    UxpAddonApis.uxp_addon_throw_error(env, nullptr, e.what());
    return nullptr;
  }
}

addon_value SameFile(addon_env env, addon_callback_info info) {
  try {
    addon_value args[2] = {};
    size_t argc = 2;
    Require(UxpAddonApis.uxp_addon_get_cb_info(env, info, &argc, args, nullptr, nullptr));
    if (argc != 2) throw std::runtime_error("Expected two file paths");
    std::error_code error;
    bool same =
        std::filesystem::equivalent(std::filesystem::u8path(ReadString(env, args[0])),
                                    std::filesystem::u8path(ReadString(env, args[1])), error);
    addon_value result = nullptr;
    Require(UxpAddonApis.uxp_addon_get_boolean(env, !error && same, &result));
    return result;
  } catch (const std::exception& e) {
    UxpAddonApis.uxp_addon_throw_error(env, nullptr, e.what());
    return nullptr;
  }
}

addon_value Init(addon_env env, addon_value exports, const addon_apis& api) {
  addon_value fn = nullptr;
  Require(api.uxp_addon_create_function(env, "exportSubset", 12, ExportSubset, nullptr, &fn));
  Require(api.uxp_addon_set_named_property(env, exports, "exportSubset", fn));
  Require(api.uxp_addon_create_function(env, "savePixels", 10, SavePixels, nullptr, &fn));
  Require(api.uxp_addon_set_named_property(env, exports, "savePixels", fn));
  Require(api.uxp_addon_create_function(env, "hasFont", 7, HasFont, nullptr, &fn));
  Require(api.uxp_addon_set_named_property(env, exports, "hasFont", fn));
  Require(api.uxp_addon_create_function(env, "sameFile", 8, SameFile, nullptr, &fn));
  Require(api.uxp_addon_set_named_property(env, exports, "sameFile", fn));
  return exports;
}

void Terminate(addon_env) {
}
}  // namespace

UXP_ADDON_INIT(Init)
UXP_ADDON_TERMINATE(Terminate)
