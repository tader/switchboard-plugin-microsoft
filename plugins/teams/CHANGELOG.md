# Changelog

## [2.0.0](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v1.0.0...teams-v2.0.0) (2026-12-29)


### ⚠ BREAKING CHANGES

* restore the classic plugin implementation for the pre-isolation runtime ([#64](https://github.com/tader/switchboard-plugin-microsoft/issues/64))

### Features

* restore the classic plugin implementation for the pre-isolation runtime ([#64](https://github.com/tader/switchboard-plugin-microsoft/issues/64)) ([e50b8f8](https://github.com/tader/switchboard-plugin-microsoft/commit/e50b8f821febb66d591f2094e266ea349e646404))

## [1.0.0](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.17.0...teams-v1.0.0) (2026-12-26)


### ⚠ BREAKING CHANGES

* isolate Microsoft sign-in, Graph apps and Teams ([#63](https://github.com/tader/switchboard-plugin-microsoft/issues/63))

### Features

* isolate Microsoft sign-in, Graph apps and Teams ([#63](https://github.com/tader/switchboard-plugin-microsoft/issues/63)) ([0077bd8](https://github.com/tader/switchboard-plugin-microsoft/commit/0077bd881aa2e7ff805b5e88469e162f4c476d19))
* **teams:** accept Markdown in messages and replies ([#62](https://github.com/tader/switchboard-plugin-microsoft/issues/62)) ([f606fb0](https://github.com/tader/switchboard-plugin-microsoft/commit/f606fb01faffcd8b05e26520363453d9912c6ef4))
* **teams:** include a message locator fallback in expired reply-target errors ([#60](https://github.com/tader/switchboard-plugin-microsoft/issues/60)) ([cba149b](https://github.com/tader/switchboard-plugin-microsoft/commit/cba149b00e83a4b251275fce23d73c3da0b50d54))

## [0.17.0](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.16.0...teams-v0.17.0) (2026-12-11)


### Features

* agent usage guidance for Teams, mail and Office files ([#58](https://github.com/tader/switchboard-plugin-microsoft/issues/58)) ([3bc6714](https://github.com/tader/switchboard-plugin-microsoft/commit/3bc671416417db003e9f6af61a17ddf6943a003c))

## [0.16.0](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.15.0...teams-v0.16.0) (2026-11-27)


### Features

* add reviewed Microsoft activity response previews ([#52](https://github.com/tader/switchboard-plugin-microsoft/issues/52)) ([4f1dbe2](https://github.com/tader/switchboard-plugin-microsoft/commit/4f1dbe2871ff9fe6269952dc0503a77927e9bc9b))

## [0.15.0](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.14.1...teams-v0.15.0) (2026-11-10)


### Features

* **teams:** resolve reaction participant names ([948aabe](https://github.com/tader/switchboard-plugin-microsoft/commit/948aabee2c54d3207f09d1af4c8bb494fc440f9a))

## [0.14.1](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.14.0...teams-v0.14.1) (2026-11-10)


### Bug Fixes

* **teams:** document reaction user coverage ([922b86a](https://github.com/tader/switchboard-plugin-microsoft/commit/922b86a17d5a2fbd2010177f94c97c237060c8e0))

## [0.14.0](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.13.3...teams-v0.14.0) (2026-11-10)


### Features

* **teams:** support common chat reactions ([1717cc1](https://github.com/tader/switchboard-plugin-microsoft/commit/1717cc172ff682efa0aa6c37b1c930e9477fe8ac))
* **teams:** support common chat reactions ([9dee535](https://github.com/tader/switchboard-plugin-microsoft/commit/9dee5352fe7cfd04c79ca09a0e263aac651483c6))

## [0.13.3](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.13.2...teams-v0.13.3) (2026-11-05)


### Bug Fixes

* **teams:** display readable chat titles and sender names ([469811a](https://github.com/tader/switchboard-plugin-microsoft/commit/469811a14418d569eec9be9de9ece2c533633663))
* **teams:** resolve chat titles and message sender names ([dc67e74](https://github.com/tader/switchboard-plugin-microsoft/commit/dc67e74b830e8e97a98945b3071f5bd28acb547a))

## [0.13.2](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.12.5...teams-v0.13.2) (2026-11-05)


### Features

* **teams:** support shared Messaging v1 with durable sends and auth pauses ([f8a0f50](https://github.com/tader/switchboard-plugin-microsoft/commit/f8a0f50ab56028587da0fe48efe52477b224cf40))


### Bug Fixes

* **teams:** shared Microsoft authentication and bounded Messaging discovery ([f8a0f50](https://github.com/tader/switchboard-plugin-microsoft/commit/f8a0f50ab56028587da0fe48efe52477b224cf40))
* **teams:** support the authenticated Teams self conversation ([f8a0f50](https://github.com/tader/switchboard-plugin-microsoft/commit/f8a0f50ab56028587da0fe48efe52477b224cf40))

## [0.12.5](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.12.4...teams-v0.12.5) (2026-11-02)


### Bug Fixes

* enforce Teams response limit at the transport boundary ([b9cc7eb](https://github.com/tader/switchboard-plugin-microsoft/commit/b9cc7ebdd3cac299e05f2d1bb266971db2bcb605))
* make Teams response size limit configurable ([ff2c19b](https://github.com/tader/switchboard-plugin-microsoft/commit/ff2c19bf298de0d7acbd38866e7e60269b57584b))
* make Teams response size limit configurable ([3a85d8d](https://github.com/tader/switchboard-plugin-microsoft/commit/3a85d8d4483e9ada1a034b07ecac3bd12703d430))

## [0.12.4](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.12.3...teams-v0.12.4) (2026-10-22)


### Bug Fixes

* explain automatic Microsoft browser sign-in ([#18](https://github.com/tader/switchboard-plugin-microsoft/issues/18)) ([e77a57a](https://github.com/tader/switchboard-plugin-microsoft/commit/e77a57a1a7a3d6fe264f10ff368d16a8ec1c9cc0))

## [0.12.3](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-v0.12.2...teams-v0.12.3) (2026-10-20)


### Bug Fixes

* align Teams release tags with plugin folder ([be74ed0](https://github.com/tader/switchboard-plugin-microsoft/commit/be74ed05a90e6192019674d8d1f3a0fd9d8adb8c))
* align Teams release tags with plugin folder ([8bfc7cb](https://github.com/tader/switchboard-plugin-microsoft/commit/8bfc7cb504a78be8ff0ab2161756aaec04292ce7))

## [0.12.2](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-web-v0.12.1...teams-web-v0.12.2) (2026-10-19)


### Bug Fixes

* recover Teams from an already-reconnected Microsoft source ([ac48b45](https://github.com/tader/switchboard-plugin-microsoft/commit/ac48b45e8ae37293abbd490e37a663310ab899fc))
* reuse reconnected Microsoft sessions before forcing sign-in ([0d967aa](https://github.com/tader/switchboard-plugin-microsoft/commit/0d967aa687b77817b6e34665a6da1be745eb880a))

## [0.12.1](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-web-v0.12.0...teams-web-v0.12.1) (2026-10-16)


### Bug Fixes

* use shared Microsoft authentication for Teams setup ([5deabb4](https://github.com/tader/switchboard-plugin-microsoft/commit/5deabb47a84dc84b4b37c7e6f93f0c0b611506aa))
* use shared Microsoft authentication for Teams setup ([8b778ec](https://github.com/tader/switchboard-plugin-microsoft/commit/8b778ece1fe2de2d929b5b10ee43b66dd9c1b226))

## [0.12.0](https://github.com/tader/switchboard-plugin-microsoft/compare/teams-web-v0.11.0...teams-web-v0.12.0) (2026-10-16)


### Features

* unify Microsoft authentication and add Teams and Office services ([198ced5](https://github.com/tader/switchboard-plugin-microsoft/commit/198ced52d5aa6d1bb2b08df4ffb3b5bca8eb10b7))
* unify Microsoft web authentication and expand service plugins ([0b10d14](https://github.com/tader/switchboard-plugin-microsoft/commit/0b10d144b4b3c1b852b433b8d3a3a7d3979b0732))
