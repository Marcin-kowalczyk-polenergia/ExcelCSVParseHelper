# Changelog

## [1.3.6](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.3.5...v1.3.6) (2026-12-21)


### Bug Fixes

* preserve CSV columns when only the header contains a comma ([6b1e2b2](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/6b1e2b24641362439601136cce77887ace591cb6663fafdd120f96760927429a))

## [1.3.5](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.3.4...v1.3.5) (2026-12-20)


### Bug Fixes

* improve CSV delimiter detection and handle infinity text in sign splitters ([fe51bac](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/fe51bac8ef3557147e9bd7cee9aa0d6cc1acf8047bcd0639942487a1611b50d3))

## [1.3.4](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.3.3...v1.3.4) (2026-12-18)


### Bug Fixes

* preserve workbook streams and handle non-finite values ([b91ad77](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/b91ad77872a68952a6b1a3ebccbf29ad685b546d7d5e6c11d1e002a328439ba9))

## [1.3.3](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.3.2...v1.3.3) (2026-12-15)


### Bug Fixes

* preserve text that converts to non-finite numbers in Excel ([#17](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/issues/17)) ([b079d20](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/b079d20905902d7f10b99183725310568e07151830f16d14f11d1e51fe3b1c00))

## [1.3.2](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.3.1...v1.3.2) (2026-12-15)


### Bug Fixes

* report failed Excel writes and optionally propagate exceptions ([ec52221](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/ec52221a25b002d2a76e33cfc9ae7b0d2bd2889d7c58cc077c072dc19ced4c3e))

## [1.3.1](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.3.0...v1.3.1) (2026-12-13)


### Bug Fixes

* align package metadata, Python requirements and LockFileSemaphore dependency ([1f323a9](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/1f323a9b97fd96b205a996c2c3d042cd1b236f770e61ea00fd0930d05062dc23))

## [1.3.0](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.2.7...v1.3.0) (2026-12-13)


### Features

* support explicit report dates and CSV filesystem paths ([#9](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/issues/9)) ([20bd7ff](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/20bd7ff986dc97aaf348f8aa811c2b24da2b0ecf66026857f1468d44f3d3f774))

## [1.2.7](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.2.6...v1.2.7) (2026-12-12)


### Bug Fixes

* decode UTF-8 signatures before parsing CSV headers ([336be8d](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/336be8dc119d3df40eb7ebd42a608b77aeb17cd1f6b86e16a55074d272714411))

## [1.2.6](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/compare/v1.2.5...v1.2.6) (2026-12-12)


### Bug Fixes

* handle mixed-case gzip suffixes and close only the requested workbook ([cd74225](https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/commit/cd74225ebb6fbd54964603f4635b4f305e51d0854c27865a0a7e989771ada0c9))
