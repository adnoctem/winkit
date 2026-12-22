## [3.6.2](https://github.com/adnoctem/winkit/compare/v3.6.1...v3.6.2) (2026-12-22)

### Bug Fixes

* **scripts:** report partial SMTP acceptance and protect blind recipients ([14cd796](https://github.com/adnoctem/winkit/commit/14cd796f206b8d2708bb2c6313631829799a57e3))
* **scripts:** restore Outlook message ID parsing and guard report creation ([647572d](https://github.com/adnoctem/winkit/commit/647572d73d39a0c51b0eb0e106729f9e776b72c1))

## [3.6.1](https://github.com/adnoctem/winkit/compare/v3.6.0...v3.6.1) (2026-12-20)

### Bug Fixes

* **scripts:** handle omitted SMTP recipients and validate previews ([d236f99](https://github.com/adnoctem/winkit/commit/d236f995f572d1477e9816cd27ae1d428f2d450d))

## [3.6.0](https://github.com/adnoctem/winkit/compare/v3.5.6...v3.6.0) (2026-12-20)

### Features

* **scripts:** expand AD and Exchange health checks ([6d9ec8b](https://github.com/adnoctem/winkit/commit/6d9ec8b066727bcd381bf5c7a3b47592fc84829c))
* **scripts:** select and verify 2016 levels for new AD forests ([d8621b8](https://github.com/adnoctem/winkit/commit/d8621b8ec2d5ce0b93231b53b840d445e390fa48))
* **scripts:** separate SE CU1 staging from local mailbox setup ([c9084fe](https://github.com/adnoctem/winkit/commit/c9084fee6d018c6adac7769e055c43d2847bb591))

### Bug Fixes

* **config:** pin winkit to Substrate 0.5.4 ([de4b5b6](https://github.com/adnoctem/winkit/commit/de4b5b6acde76d3724d56cce31d2a34a1acecff1))
* **scripts:** check for a pending reboot before Exchange preparation ([3de5183](https://github.com/adnoctem/winkit/commit/3de518312ff8048b7d03f2ee04033f8715aefb2a))
* **scripts:** handle missing Exchange organization names after remoting ([b2514c7](https://github.com/adnoctem/winkit/commit/b2514c7fa5f4276f64d40360feca67afdfbc2afd))
* **scripts:** isolate Exchange setup output from the remote job ([5739ed0](https://github.com/adnoctem/winkit/commit/5739ed00814b8a4451e0eb973d6d2809b9759405))
* **scripts:** reject unsupported Exchange forest levels in preflight ([a44e914](https://github.com/adnoctem/winkit/commit/a44e914207b1ff48a55f29efbdc43fbd41e6dc71))
* **scripts:** run Exchange preparation with directory access ([2a9034f](https://github.com/adnoctem/winkit/commit/2a9034fa21525e41bf8a7562eb0a7c6edb3b4948))
* **scripts:** stabilize unattended Exchange SE CU1 setup ([776d587](https://github.com/adnoctem/winkit/commit/776d587322f142d26d03a5aa1a9dba346315d812))
* **scripts:** support Exchange Server SE CU1 provisioning ([bd05cec](https://github.com/adnoctem/winkit/commit/bd05cecd9d4dca3878df7927cc6690aa365abdf3))
* **scripts:** validate directory reports and offline join provisioning ([61fc8af](https://github.com/adnoctem/winkit/commit/61fc8afd9693f5009ff3dfc4b7daa1b220db1af1))
* **scripts:** verify Exchange preparation domains against AD partitions ([9326a85](https://github.com/adnoctem/winkit/commit/9326a85baa37f319e2b96581d2e392527e902619))
* **scripts:** verify Mailbox state through the Exchange endpoint ([379e918](https://github.com/adnoctem/winkit/commit/379e918c35eb7f080384e92cc382ac7a0efcaffc))
* **scripts:** verify replica transitions and server restart readiness ([1f78db0](https://github.com/adnoctem/winkit/commit/1f78db03af31301008addbc8a41e956e9888aa26))

## [3.5.6](https://github.com/adnoctem/winkit/compare/v3.5.5...v3.5.6) (2026-12-13)

### Bug Fixes

* **scripts:** honor PSD1 package groups during bloatware cleanup ([f96522c](https://github.com/adnoctem/winkit/commit/f96522ca32279b92ff1bb9b45edbd5b785bc7753))
* **scripts:** recognize an installed but unconfigured AD DS role ([bab3a42](https://github.com/adnoctem/winkit/commit/bab3a4293b405fc0a161ce5f6b93c52709d1efa2))
* **scripts:** report DC diagnostic outcomes accurately ([833c67e](https://github.com/adnoctem/winkit/commit/833c67e73d782d72fbc5c57c265c1d91539f17ed))
* **scripts:** stop DC provisioning at a failed phase ([9f7d5b3](https://github.com/adnoctem/winkit/commit/9f7d5b36795cdb39316f51c72fbd6dc63abca447))
* **scripts:** verify the first DC restart over WinRM ([5bb90ec](https://github.com/adnoctem/winkit/commit/5bb90ec4c4051b7cfacd9c24e465eb46ccd3feda))

## [3.5.5](https://github.com/adnoctem/winkit/compare/v3.5.4...v3.5.5) (2026-12-13)

### Bug Fixes

* **config:** pin winkit to published Substrate 0.5.3 ([58de575](https://github.com/adnoctem/winkit/commit/58de5754e6ca53d3184efe629c058a2bdd1e9c4a))
* **scripts:** match the LinkedIn package in default app cleanup ([13a55d5](https://github.com/adnoctem/winkit/commit/13a55d5d07ab7c38cd8bafae3a5abbce28d2eb3a))
* **scripts:** propagate child operation failures in the optimizer ([841c84f](https://github.com/adnoctem/winkit/commit/841c84f664c05e1ff9f0abf15bbf8f67b4d7f3d6))
* **scripts:** refresh desktop widgets after taskbar policy changes ([777d164](https://github.com/adnoctem/winkit/commit/777d1645ce8268dbb027cde3e6c701de5619955b))
* **scripts:** skip unconfigured browser policies during audit ([60219b2](https://github.com/adnoctem/winkit/commit/60219b2aec1e11f236e4fcbe0c23d237e49d4fda))
* **scripts:** verify Copilot uninstall outcomes ([8ea5d86](https://github.com/adnoctem/winkit/commit/8ea5d8647daa532c937af429d3905a65b3e0773a))

## [3.5.4](https://github.com/adnoctem/winkit/compare/v3.5.3...v3.5.4) (2026-12-12)

### Bug Fixes

* **config:** gate release dispatch on tested Windows revisions ([df53c9a](https://github.com/adnoctem/winkit/commit/df53c9a23f2dd8156a73890c8641f0e4ff4dec9d))
* **config:** pin consumers and test fixtures to Substrate 0.5.1 ([116a5aa](https://github.com/adnoctem/winkit/commit/116a5aa0b177274fd0980c52e38f326fa73a48fe))
* **config:** pin winkit to published Substrate 0.5.2 ([7c10472](https://github.com/adnoctem/winkit/commit/7c104729c4ef30121bcf47c1b83c621e368233dd))
* **config:** provision Windows test prerequisites for both hosts ([7bbfd9d](https://github.com/adnoctem/winkit/commit/7bbfd9d47923bcdfd58f3e10f7cb1c9e4d1fc553))
* **docs:** correct distribution and DHCP restore guidance ([aa5dacd](https://github.com/adnoctem/winkit/commit/aa5dacdbe715161944f07df6efced6b0ad801d5a))
* **scripts:** consolidate desktop registry progress ([a14443a](https://github.com/adnoctem/winkit/commit/a14443a97d95117d5399c29091a28f184cbd09c8))
* **scripts:** consolidate privacy and notification progress ([18f1431](https://github.com/adnoctem/winkit/commit/18f143197792a822169d8df89e34c152cffd11ae))
* **scripts:** display WinGet installation phases ([7c286ea](https://github.com/adnoctem/winkit/commit/7c286ea87072033cde0b1454a248b66e6a97023e))
* **scripts:** forward launcher arguments and child exit codes ([5aa28f5](https://github.com/adnoctem/winkit/commit/5aa28f5a8d59a46671431a5f0f00ea387816b680))
* **scripts:** honor DNS previews and declined changes ([bebe859](https://github.com/adnoctem/winkit/commit/bebe8594bd9ce1c19fe68c487634eed9eb5b7d16))
* **scripts:** honor previews and release the Wake-on-LAN socket ([114ca95](https://github.com/adnoctem/winkit/commit/114ca959355e8fad3e3a0c6e3e3bca5f9be08f71))
* **scripts:** isolate default profile privacy settings ([5461bb6](https://github.com/adnoctem/winkit/commit/5461bb698face72ebe182fb8b1030d0b79a6505e))
* **scripts:** keep desktop profile hives mounted through verification ([a5f8e50](https://github.com/adnoctem/winkit/commit/a5f8e505c6668c4ed04bffb9970e1b64ec6b36c8))
* **scripts:** keep launcher output visible and summarize optimizer progress ([b4dfc1f](https://github.com/adnoctem/winkit/commit/b4dfc1f39fb2ec8ff0080d241933c4520d982d0c))
* **scripts:** make DHCP backup and restore scope explicit ([1cfde90](https://github.com/adnoctem/winkit/commit/1cfde90c3c687ae48775bf6370ca31cbd75cecc5))
* **scripts:** preserve caller terminal titles across entry points ([f4c00a4](https://github.com/adnoctem/winkit/commit/f4c00a47154a2432d0516c1d570bae3c00e53793))
* **scripts:** preserve unmanaged hosts entries on apply and undo ([99b45c2](https://github.com/adnoctem/winkit/commit/99b45c2418bae13b1958270be757197933c9e216))
* **scripts:** propagate child failures through provisioning steps ([442c97c](https://github.com/adnoctem/winkit/commit/442c97cdedf9d4b7eef22751e4ba8dc851dd23b7))
* **scripts:** record confirmed terminal registry outcomes ([ca3067d](https://github.com/adnoctem/winkit/commit/ca3067d9b26d27ada4f4fe674aa6abb8eee10186))
* **scripts:** release default hives after provisioning and telemetry settings ([f82d79a](https://github.com/adnoctem/winkit/commit/f82d79a8927e31ed347e203e93fd69c372f92d5c))
* **scripts:** report individual move failures and preview results ([c8c2344](https://github.com/adnoctem/winkit/commit/c8c2344befedf065be2058b0e8a49d4be1a715bc))
* **scripts:** report profile import progress during long operations ([a60a935](https://github.com/adnoctem/winkit/commit/a60a9357ca7b88c367948b26e47bda2b4fccd435))
* **scripts:** respect progress preferences during server operations ([9cf441c](https://github.com/adnoctem/winkit/commit/9cf441cd037ff6b036d908aa805d4fb516553261))
* **scripts:** share SysPrep test state with nested script invocations ([9566134](https://github.com/adnoctem/winkit/commit/9566134f16ffc51c066b951086732363d6faf53f))
* **scripts:** stop Exchange health checks on download or signature failure ([84d39fc](https://github.com/adnoctem/winkit/commit/84d39fc5164c3d4ceaa96177052ef4c4573e5353))
* **scripts:** summarize policy and system changes ([db13387](https://github.com/adnoctem/winkit/commit/db133878838917179ba11db7a7615fd6fc9110fd))
* **scripts:** use shared progress contexts for Outlook operations ([a30ddb8](https://github.com/adnoctem/winkit/commit/a30ddb81a255d96cacf3fe0fd18105675474756f))
* **scripts:** verify and stage the portable PDF printer ([2827fbb](https://github.com/adnoctem/winkit/commit/2827fbbf44d2f13c4f4d5a4b5eef145e963f1cc4))
* **scripts:** verify downloaded Microsoft installers before use ([3ddc00b](https://github.com/adnoctem/winkit/commit/3ddc00b019f56c952e1144c20bd2400c5491e223))
* **tools:** checksum only archives produced by the current build ([b279fe7](https://github.com/adnoctem/winkit/commit/b279fe7ad438b75a3eb03b6b8a607cc0267b0cf7))
* **tools:** exercise the packaged toolkit in an authenticated Windows guest ([f81946d](https://github.com/adnoctem/winkit/commit/f81946d6a02bd8c5bb6cb71b5cef9bd2e1fe1fa6))
* **tools:** scope source checks and avoid excluded caches ([48b0cb2](https://github.com/adnoctem/winkit/commit/48b0cb20488f1877329a4b25549144f65551bcd7))
* **tools:** use the test volume for final-pass previews ([3676ab2](https://github.com/adnoctem/winkit/commit/3676ab234cbaf49ebd24ff24b78c68eca03f42b1))
* **tools:** verify SysPrep against a disposable guest hive ([8440dae](https://github.com/adnoctem/winkit/commit/8440dae8a678bb6f46160a894e5959d4c625d7de))

## [3.5.3](https://github.com/adnoctem/winkit/compare/v3.5.2...v3.5.3) (2026-11-23)

### Bug Fixes

* **scripts:** correct migration inventory and final-pass safety ([c64e316](https://github.com/adnoctem/winkit/commit/c64e316d4f0051b007f0829a0c1e09a7757990d0))
* **scripts:** correct profile import permissions and audit warnings ([246c678](https://github.com/adnoctem/winkit/commit/246c678963be9b5e0c3689f4f6bdecfc4cbb5c28))

## [3.5.2](https://github.com/adnoctem/winkit/compare/v3.5.1...v3.5.2) (2026-11-20)

### Bug Fixes

* **scripts:** load in-box modules before dry runs switch WhatIf on ([b81ba4f](https://github.com/adnoctem/winkit/commit/b81ba4fc47900e6f41be9bbcc5df8b7ebeb01df9))
* **scripts:** write JSON reports with two-space indentation ([a82d967](https://github.com/adnoctem/winkit/commit/a82d967fb989188b15a5dc9f822128d7b0959e66))

## [3.5.1](https://github.com/adnoctem/winkit/compare/v3.5.0...v3.5.1) (2026-11-20)

### Bug Fixes

- **scripts:** write the import's dry-run report when asked for
  ([780041c](https://github.com/adnoctem/winkit/commit/780041c0dfa16285cdf1fcf1a4a6f0f3f8c161fc))

## [3.5.0](https://github.com/adnoctem/winkit/compare/v3.4.1...v3.5.0) (2026-11-20)

### Features

- **scripts:** add profile delivery evidence to the Outlook account inventory
  ([e3f85fc](https://github.com/adnoctem/winkit/commit/e3f85fc75e33cdec6506c13b6ac8e7774908b73a))

### Bug Fixes

- **scripts:** let the legacy path repair retire unfinished Office runs
  ([efb8fb4](https://github.com/adnoctem/winkit/commit/efb8fb487a922ec0d7757be67b1305e02258e4c5))

## [3.4.1](https://github.com/adnoctem/winkit/compare/v3.4.0...v3.4.1) (2026-11-19)

### Bug Fixes

- **scripts:** import into profiles with Windows system junctions
  ([f2c0ef9](https://github.com/adnoctem/winkit/commit/f2c0ef9abb8e78dc6edb5949ba57858b32cbf8cc))
- **scripts:** keep inventory dry runs free of WhatIf output
  ([63631eb](https://github.com/adnoctem/winkit/commit/63631eb36299cb10c1538e3b8dc0428caceac049))

## [3.4.0](https://github.com/adnoctem/winkit/compare/v3.3.0...v3.4.0) (2026-11-18)

### Features

- **scripts:** detect and map the user's home drive
  ([8b44fb4](https://github.com/adnoctem/winkit/commit/8b44fb4406d8eea199ea88ea6f731c8b0ee10401))
- **scripts:** find owning programs beyond install locations
  ([53be709](https://github.com/adnoctem/winkit/commit/53be709d2da41a8df21865549aa91e7619e76560))
- **scripts:** map only selected and non-empty folders by default
  ([4b35d1b](https://github.com/adnoctem/winkit/commit/4b35d1b3e3273fc7591f42180145df4fb0f03f6d))
- **scripts:** plan a final pass from the live old computer
  ([1da77e7](https://github.com/adnoctem/winkit/commit/1da77e7f6adbedec39277609e5f22afc77cda27e))

### Bug Fixes

- **scripts:** check path lengths at each mapped target
  ([d6df13d](https://github.com/adnoctem/winkit/commit/d6df13d702de88ae54f68d5f3cdabd25f8d837e9))
- **scripts:** report nested folders, links and dates readably
  ([55e9f1b](https://github.com/adnoctem/winkit/commit/55e9f1b13d541d6742d09160dade74e0c0c9b687))

## [3.3.0](https://github.com/adnoctem/winkit/compare/v3.2.1...v3.3.0) (2026-11-17)

### Features

- **scripts:** import folder maps with nested mappings
  ([3b74e2a](https://github.com/adnoctem/winkit/commit/3b74e2ad9e6f796d451070b723e3d8b09524401e))
- **scripts:** plan user data migration as an import folder map
  ([f89e91b](https://github.com/adnoctem/winkit/commit/f89e91bf95404b21ce908c6f1747d190a5163040))

### Bug Fixes

- **scripts:** write readable JSON reports on Windows PowerShell
  ([69eb0ab](https://github.com/adnoctem/winkit/commit/69eb0ab00817e7e614c7e270da19dc7405c95a41))

## [3.2.1](https://github.com/adnoctem/winkit/compare/v3.2.0...v3.2.1) (2026-11-17)

### Bug Fixes

- **scripts:** repair fixed-drive scan in user data inventory
  ([9f99a9a](https://github.com/adnoctem/winkit/commit/9f99a9a6c41821708fcdb78b921d0427ea46ef47))

## [3.2.0](https://github.com/adnoctem/winkit/compare/v3.1.0...v3.2.0) (2026-11-16)

### Features

- **scripts:** add legacy Office path repair ([3709919](https://github.com/adnoctem/winkit/commit/3709919e4bcdef367256cea599b710ec9c5e9ac4))
- **scripts:** add managed path provisioning ([6b7bec9](https://github.com/adnoctem/winkit/commit/6b7bec960b528bc82472b5f1eb220859439c5b74))
- **scripts:** add user data inventory ([d9e03c0](https://github.com/adnoctem/winkit/commit/d9e03c0ffdd53ab90ccfcd5115a69bb10431f4d2))
- **scripts:** migrate all legacy PSFoundation paths
  ([1fde374](https://github.com/adnoctem/winkit/commit/1fde3749db77227ff1c31282fbb74fa8b0e76ce5))

### Bug Fixes

- **scripts:** harden profile import paths ([e9b9f4d](https://github.com/adnoctem/winkit/commit/e9b9f4d2ad750efdd0258c195d06c1cbfdc6971a))
- **scripts:** keep Outlook checkpoints when metadata fails
  ([e5be851](https://github.com/adnoctem/winkit/commit/e5be851a6ba2129b44f510d39c47199144965b90))
- **scripts:** report Outlook checkpoint failures consistently
  ([8202f9d](https://github.com/adnoctem/winkit/commit/8202f9dbfcee6620cb8c07812f31401c2b8bddd1))
- **scripts:** skip unreadable Outlook stores during checkpoint discovery
  ([1a38b3e](https://github.com/adnoctem/winkit/commit/1a38b3e6ce807165ba618ab281f6dfff798e38ef))

## [3.1.0](https://github.com/adnoctem/winkit/compare/v3.0.0...v3.1.0) (2026-11-09)

### Features

- **scripts:** add AD export and account-map API
  ([8b509e0](https://github.com/adnoctem/winkit/commit/8b509e020b62019a5275869e54c78a52ee3e9a19))

### Bug Fixes

- **scripts:** treat home and profile attributes as optional in AD exports
  ([634b1d5](https://github.com/adnoctem/winkit/commit/634b1d552ab62ab4d0037425d7b5cda146c14ea9))
- **scripts:** use generic WireGuard endpoint default
  ([386442b](https://github.com/adnoctem/winkit/commit/386442bcada1c33f34461bd8e72c5935e92b7957))

## [3.0.0](https://github.com/adnoctem/winkit/compare/v2.4.0...v3.0.0) (2026-11-03)

### ⚠ BREAKING CHANGES

- **scripts:** Convert-HTMLToPDF.ps1 now requires SecureString values for ApiKey, returns a structured operation result from PassThru, and
  requires Overwrite when a PDF or pdf.manifest.json already exists. Environment key configuration remains supported; use result.OutputPath
  for the PDF path.

### Bug Fixes

- **scripts:** audit PDF conversion and preserve binary responses
  ([328b780](https://github.com/adnoctem/winkit/commit/328b78081c3bc5dddb096c1243660e187ee792cb))

## [2.4.0](https://github.com/adnoctem/winkit/compare/v2.3.0...v2.4.0) (2026-11-03)

### Features

- **scripts:** add press release build ([6e77fa5](https://github.com/adnoctem/winkit/commit/6e77fa51e358e218950d1c34823c439e3f777def))

## [2.3.0](https://github.com/adnoctem/winkit/compare/v2.2.2...v2.3.0) (2026-11-02)

### Features

- **scripts:** build derived pfSense configurations from an existing backup
  ([f4ab0e0](https://github.com/adnoctem/winkit/commit/f4ab0e0b4f87eb5b22fc904691b04e8008282a2b))
- **scripts:** import staged user profile data
  ([c5baf48](https://github.com/adnoctem/winkit/commit/c5baf480e45c5a92826149cebb026d0b4e2e839e))

## [2.2.2](https://github.com/adnoctem/winkit/compare/v2.2.1...v2.2.2) (2026-10-30)

### Bug Fixes

- **scripts:** report the delivery store a 2007 client cannot name
  ([14ec1d2](https://github.com/adnoctem/winkit/commit/14ec1d2a840be81d24df5595534afba63aa8f732))
- **scripts:** require Substrate 0.2.1 for delivery store resolution
  ([c5ae202](https://github.com/adnoctem/winkit/commit/c5ae202b0539615f063876223ca095fde210b992))

## [2.2.1](https://github.com/adnoctem/winkit/compare/v2.2.0...v2.2.1) (2026-10-29)

### Bug Fixes

- **scripts:** fail closed when a client cannot report delivery stores
  ([94ca51a](https://github.com/adnoctem/winkit/commit/94ca51a5a9a7c34ff2a1c7213d036bdabc44e031))

## [2.2.0](https://github.com/adnoctem/winkit/compare/v2.1.0...v2.2.0) (2026-10-28)

### Features

- **scripts:** classify Outlook stores by their delivering accounts
  ([c796e47](https://github.com/adnoctem/winkit/commit/c796e4739618de151daf1800d4453e270cf89083))

## [2.1.0](https://github.com/adnoctem/winkit/compare/v2.0.1...v2.1.0) (2026-10-20)

### Features

- **scripts:** survey Outlook mail before archiving
  ([06551ec](https://github.com/adnoctem/winkit/commit/06551ec2a986a1bbbe949e025398295c2cf4aaf8))

## [2.0.1](https://github.com/adnoctem/winkit/compare/v2.0.0...v2.0.1) (2026-10-20)

### Bug Fixes

- **scripts:** record planner diagnostics in the Outlook archive report
  ([d43a993](https://github.com/adnoctem/winkit/commit/d43a9930812588203b71bc68f79006653aee2b2f))
- **scripts:** stop the Outlook archive when an item Class is unreadable
  ([b10966a](https://github.com/adnoctem/winkit/commit/b10966a901c1fbbe73a075f77f372454f0c8aa70))
- **scripts:** warn when the Outlook archive matches none of what it read
  ([1b0892b](https://github.com/adnoctem/winkit/commit/1b0892b3429c3aefc1b92b73f25f3f8abadcc579))

## [2.0.0](https://github.com/adnoctem/winkit/compare/v1.8.0...v2.0.0) (2026-10-20)

### ⚠ BREAKING CHANGES

- **scripts:** winkit's runtime dependency is now AdNoctem.Substrate.PowerShell 0.1.1 instead of PSFoundation. The installer acquires it
  from PSGallery during installation; previously installed PSFoundation modules are deliberately left in place and can be removed
  separately. Consumers pinning winkit's requirements.psd1, or importing PSFoundation alongside winkit scripts, must move to the Substrate
  module.

### Features

- **scripts:** require the Substrate runtime module
  ([46f2ba2](https://github.com/adnoctem/winkit/commit/46f2ba23b7f9a6021536c1ead30d9e4cfac5f14d))

## [1.8.0](https://github.com/adnoctem/winkit/compare/v1.7.3...v1.8.0) (2026-10-03)

### Features

- **scripts:** support splitting and optimizing existing Outlook archives
  ([a61f631](https://github.com/adnoctem/winkit/commit/a61f6317e97c40b1502b49e483e3a98870b67b0b))

## [1.7.3](https://github.com/adnoctem/winkit/compare/v1.7.2...v1.7.3) (2026-09-30)

### Bug Fixes

- **scripts:** name winkit's operation log directory explicitly
  ([cefed0e](https://github.com/adnoctem/winkit/commit/cefed0e20dbda027bacce340b3b79dc0cf10efb1)), closes
  [#Requires](https://github.com/adnoctem/winkit/issues/Requires)

## [1.7.2](https://github.com/adnoctem/winkit/compare/v1.7.1...v1.7.2) (2026-09-30)

### Bug Fixes

- **scripts:** harden archiving from OST-backed Outlook stores
  ([39e19f0](https://github.com/adnoctem/winkit/commit/39e19f09d44f65b0e2edeb34c0195817230cdb9c))

## [1.7.1](https://github.com/adnoctem/winkit/compare/v1.7.0...v1.7.1) (2026-09-29)

### Bug Fixes

- **scripts:** handle large Outlook files in backup progress
  ([375dbe8](https://github.com/adnoctem/winkit/commit/375dbe8a60097b9c28f7e5a19f76f300aaed0f3a))

## [1.7.0](https://github.com/adnoctem/winkit/compare/v1.6.2...v1.7.0) (2026-09-29)

### Features

- **scripts:** add Outlook checkpoints and retire migration pilot interface
  ([4e3fa8b](https://github.com/adnoctem/winkit/commit/4e3fa8ba1b5ccd8e80f8c6caa6fbaa1189e7d2ff))

## [1.6.2](https://github.com/adnoctem/winkit/compare/v1.6.1...v1.6.2) (2026-09-29)

### Bug Fixes

- **scripts:** require PSFoundation 1.7.4 for Office deployment
  ([553a3c3](https://github.com/adnoctem/winkit/commit/553a3c3c285cf52b669dbc4e23e4b3b7c695da92))

## [1.6.1](https://github.com/adnoctem/winkit/compare/v1.6.0...v1.6.1) (2026-09-28)

### Bug Fixes

- **scripts:** require corrected ODT validation for Office deployment
  ([7c4e12d](https://github.com/adnoctem/winkit/commit/7c4e12db693b58f0c446fe92f67b644de26bed40))

## [1.6.0](https://github.com/adnoctem/winkit/compare/v1.5.1...v1.6.0) (2026-09-28)

### Features

- **scripts:** extend Outlook archive and repair workflows
  ([0a054e5](https://github.com/adnoctem/winkit/commit/0a054e5d845e13071735689161203732c6970124))

## [1.5.1](https://github.com/adnoctem/winkit/compare/v1.5.0...v1.5.1) (2026-09-28)

### Bug Fixes

- **scripts:** sort Outlook report results by received date
  ([96a1bf5](https://github.com/adnoctem/winkit/commit/96a1bf5f4d64fc6d22e635f2bb41ee6d28c66eea))

## [1.5.0](https://github.com/adnoctem/winkit/compare/v1.4.4...v1.5.0) (2026-09-28)

### Features

- **scripts:** add Outlook folder selection and PST backups
  ([33badff](https://github.com/adnoctem/winkit/commit/33badff377b9bccf96fb8ae2162f8108ddcdb94e))

## [1.4.4](https://github.com/adnoctem/winkit/compare/v1.4.3...v1.4.4) (2026-09-28)

### Bug Fixes

- **scripts:** guard Outlook automation against elevated execution
  ([2eb1821](https://github.com/adnoctem/winkit/commit/2eb1821d626c1f15db0a183fad87b8b9ec8fcad7))

## [1.4.3](https://github.com/adnoctem/winkit/compare/v1.4.2...v1.4.3) (2026-09-28)

### Bug Fixes

- **dist:** add registered winkit installation lifecycle management
  ([285dbcb](https://github.com/adnoctem/winkit/commit/285dbcb30dec47f26f273bc2234503130df8d94f))

## [1.4.2](https://github.com/adnoctem/winkit/compare/v1.4.1...v1.4.2) (2026-09-28)

### Bug Fixes

- **scripts:** repair installer pipeline execution and use environment configuration
  ([f6d151a](https://github.com/adnoctem/winkit/commit/f6d151a1dc3eef044ce244247852f1176a78cd99))

## [1.4.1](https://github.com/adnoctem/winkit/compare/v1.4.0...v1.4.1) (2026-09-28)

### Bug Fixes

- **scripts:** support scoped Office migration pilots
  ([b6a00c7](https://github.com/adnoctem/winkit/commit/b6a00c7eb9a2aa94176e7024b6c628e91e5efd40))

## [1.4.0](https://github.com/adnoctem/winkit/compare/v1.3.1...v1.4.0) (2026-09-22)

### Features

- **scripts:** add standalone release installer
  ([8a3a2e9](https://github.com/adnoctem/winkit/commit/8a3a2e92be5f0147db962dfbe7e8d8419704908e))

### Bug Fixes

- **config:** add `prepareCmd` to .releaserc ([e28ba79](https://github.com/adnoctem/winkit/commit/e28ba79e09d348cd2c3c16df71d23bc896286290))

## [1.3.1](https://github.com/adnoctem/winkit/compare/v1.3.0...v1.3.1) (2026-09-21)

### Bug Fixes

- **scripts:** harden Outlook archiving and migration safeguards
  ([2be946e](https://github.com/adnoctem/winkit/commit/2be946e231f87f8598f5ff10e201565e700c0f4f))

## [1.3.0](https://github.com/adnoctem/winkit/compare/v1.2.3...v1.3.0) (2026-09-17)

### Features

- **scripts:** add maintenance scripts to backup .kdbx databases
  ([b7c7379](https://github.com/adnoctem/winkit/commit/b7c7379e81f1e4b4e274ada18a49c7ccda7f4c5e))

## [1.2.3](https://github.com/adnoctem/winkit/compare/v1.2.2...v1.2.3) (2026-09-17)

### Bug Fixes

- **scripts:** complete the Group Policy pipeline on PSFoundation 1.4.0
  ([99b0ae4](https://github.com/adnoctem/winkit/commit/99b0ae4e7fdef9b4bf9e081225259126325729f7))

## [1.2.2](https://github.com/adnoctem/winkit/compare/v1.2.1...v1.2.2) (2026-09-16)

### Bug Fixes

- **tools:** use closing-quote capture group when bumping dependency versions
  ([e24054e](https://github.com/adnoctem/winkit/commit/e24054e32c65d8c5936b76c65ed52d7d86c72b03))

## [1.2.1](https://github.com/adnoctem/winkit/compare/v1.2.0...v1.2.1) (2026-08-21)

### Bug Fixes

- **scripts:** persist synthetic items in the target folder
  ([71fc7db](https://github.com/adnoctem/winkit/commit/71fc7db1e451cdbd31383f2ac69ae03096b4ee1f))

## [1.2.0](https://github.com/adnoctem/winkit/compare/v1.1.0...v1.2.0) (2026-08-21)

### Features

- **scripts:** add New-TestOutlookMessage synthetic fixture generator
  ([61f407f](https://github.com/adnoctem/winkit/commit/61f407fbdc6c6646effd24d8974410c75b37da7e))
- **tools:** run winkit Pester suites and support test -Outlook
  ([77586a0](https://github.com/adnoctem/winkit/commit/77586a0ba64877958b27bb7534e44db9f09f8544))

### Bug Fixes

- **scripts:** enforce Outlook 2007+ floor and drop broken archive stub
  ([ea437f0](https://github.com/adnoctem/winkit/commit/ea437f05017741df52e03123bf29ec30b2d31668))

## [1.1.0](https://github.com/adnoctem/winkit/compare/v1.0.0...v1.1.0) (2026-08-18)

### Features

- **scripts:** add AD/Exchange orchestration, removal, and system tooling
  ([5cc2f20](https://github.com/adnoctem/winkit/commit/5cc2f2020bb209e299011514278dce1db1b612b1)), closes
  [#4799](https://github.com/adnoctem/winkit/issues/4799)
- **scripts:** expand ADDS toolkit and adopt PSFoundation 1.2.0
  ([8f9a9dd](https://github.com/adnoctem/winkit/commit/8f9a9ddcc18efc33a338c74d6c587d7695544c86))

## 1.0.0 (2026-08-10)

### Features

- add `host` and `path` library ([3b1301a](https://github.com/adnoctem/winkit/commit/3b1301aeb465746684531fa9144018590d30bee6))
- add `Repair-WSL` and start Office scripts ([d481bf4](https://github.com/adnoctem/winkit/commit/d481bf437d1ef6d3e20d69e6cf9202f2d348debf))
- add `Update-AutoDNSZones` ([6b8b2cb](https://github.com/adnoctem/winkit/commit/6b8b2cb0133e47ae342a9c08263c6f8edbca03e0))
- add expand configuration in `Update-AutoDNSZones`
  ([10c0893](https://github.com/adnoctem/winkit/commit/10c0893d5ad08af5980e9b1531e942918e4f07cd))
- add hosts blocklist, secure DNS, TCP, power plan, and disk optimization scripts
  ([f434c32](https://github.com/adnoctem/winkit/commit/f434c32ec4f460ef0c8cdeb62c5c09e6be142a2a))
- add IPv6 features to `networking.ps1` ([220ee62](https://github.com/adnoctem/winkit/commit/220ee62ce122bfc6bdcbb1d366ac8a66eccd8d29))
- add majority of planned features in `scripts`
  ([91be888](https://github.com/adnoctem/winkit/commit/91be888606be1107ee156234da2e5dae6acdfe58))
- add script to change text file encoding ([af3aaf3](https://github.com/adnoctem/winkit/commit/af3aaf3c246d63f57ab49f7ab558379f86ccdf64))
- finish repository housekeeping and add plethora of features
  ([6fc132c](https://github.com/adnoctem/winkit/commit/6fc132cabbfcf30e71d68cc85bbbbfc348f63f4f))
- harden and standardize all scripts ([f46ae88](https://github.com/adnoctem/winkit/commit/f46ae88a7105a39dc32f7b560f055b60d2213ad1))
- rewrite `networking.ps1` ([630c76c](https://github.com/adnoctem/winkit/commit/630c76c6c7cf606de99a80cac20547c32f71efc7))
- **scripts/Windows:** add `Find-OffHoursActivity`
  ([a66ce65](https://github.com/adnoctem/winkit/commit/a66ce65d662a9fabae3525049f063d0ebaf5abe4))
- **scripts:** add `Export-AD` script ([e03613f](https://github.com/adnoctem/winkit/commit/e03613f40b51413bebc2739428c0faba06833983))
- **scripts:** add Find-MACAddress and migrate console output to Write-Log
  ([d172c33](https://github.com/adnoctem/winkit/commit/d172c332bf058c99fcf3c7f69cdcadcce3b07686))
- **scripts:** add script `New-WGConfigurations`
  ([a1d6425](https://github.com/adnoctem/winkit/commit/a1d64256e1d1f86ef7b65bfd3f74975cac0bf199))
- **security:** add semantic Windows Event Log API and integration
  ([09138be](https://github.com/adnoctem/winkit/commit/09138bea3a5cb69c2d7c8b830445977304c0a79c))

### Bug Fixes

- **ci:** grant dispatch job contents:write for repository_dispatch
  ([505c266](https://github.com/adnoctem/winkit/commit/505c26610a2378e4fb7671635429be95bc4e23e9))
- correct DHCP import Cmdlet ([1a0c404](https://github.com/adnoctem/winkit/commit/1a0c4043085b42201d1bcdb4322a3fb3e65c0641))
- **lib/settings:** add missing `function` keyword
  ([9501a49](https://github.com/adnoctem/winkit/commit/9501a498438c2a003a4f218b93dc72a61956f03e))
- repair module import paths and registry value existence checks
  ([ba1bd50](https://github.com/adnoctem/winkit/commit/ba1bd502f965b91a7e49b10ccd52c6ae21b1d98a))
- **scripts:** fix `Export-AD` with PS2 compatibility
  ([d1bca4a](https://github.com/adnoctem/winkit/commit/d1bca4ae84426ebc50cdc0bde20949e986589248))
- **scripts:** prevent false-positive DNS change detection and clean up output
  ([393253d](https://github.com/adnoctem/winkit/commit/393253d6dddd1a1f969483fe5b72de62c1cf6c47))
