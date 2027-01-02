# @stll/folio-nuxt

## 0.7.2

### Patch Changes

- Updated dependencies [[`19b75f1`](https://github.com/stella/folio/commit/19b75f1001fbd1874d808c1ce86366031a6212ff)]:
  - @stll/folio-vue@0.52.0

## 0.7.1

### Patch Changes

- Updated dependencies [[`832dd06`](https://github.com/stella/folio/commit/832dd06e9f46e25baac5e1138f80254c138d7832), [`30a1810`](https://github.com/stella/folio/commit/30a18108d21e80ef733e03978c264fe7132fead8), [`d519305`](https://github.com/stella/folio/commit/d5193051a840ec4d42d26d992282f2139560dba2), [`58cf765`](https://github.com/stella/folio/commit/58cf76528d44264b1933959a6de8bdc2655c3bd0), [`51cf845`](https://github.com/stella/folio/commit/51cf84587669ec18e93f32d60a4cbdd5a6072ef1), [`3b6e140`](https://github.com/stella/folio/commit/3b6e140c9d48ef774ad8ee4b0dac6d4ae5684eec), [`d519305`](https://github.com/stella/folio/commit/d5193051a840ec4d42d26d992282f2139560dba2)]:
  - @stll/folio-vue@0.51.0

## 0.7.0

### Minor Changes

- [#5107](https://github.com/stella/folio/pull/5107) [`e26cbd3`](https://github.com/stella/folio/commit/e26cbd3519bec28a7d2ca77c06d1b753dcaedd82) Thanks [@jan-kubica](https://github.com/jan-kubica)! - `react` is no longer a peer dependency and `use-intl` no longer a dependency. The Vue editor reads folio's message catalogs itself, so a Vue or Nuxt app can remove `react` if it installed it only for folio.

### Patch Changes

- Updated dependencies [[`95eaa12`](https://github.com/stella/folio/commit/95eaa12621e7275de91cd2f1b514f40bea8ac671), [`8b83265`](https://github.com/stella/folio/commit/8b8326571ab8b796ab0d905a2084b46facfc765a), [`dc98158`](https://github.com/stella/folio/commit/dc98158371f067d0da4f6846c51ad912c038555d), [`87e9f53`](https://github.com/stella/folio/commit/87e9f5370c4ca22ba7cac9a588d70b50ccc2d54e), [`e26cbd3`](https://github.com/stella/folio/commit/e26cbd3519bec28a7d2ca77c06d1b753dcaedd82)]:
  - @stll/folio-vue@0.50.0

## 0.6.0

### Minor Changes

- [#5033](https://github.com/stella/folio/pull/5033) [`90b3a45`](https://github.com/stella/folio/commit/90b3a45cb2336ca00fc292db3f1ea1b8b2a77fb0) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Run every text drag, cell drag and table resize on the pages through one shared pointer gesture. In the Vue editor, dragging past the end of a cell's text now selects the whole cell, and the insert button stays away while a border is dragged. `useTableResize` is gone: the Vue editor resizes tables itself.

### Patch Changes

- Updated dependencies [[`8e0586c`](https://github.com/stella/folio/commit/8e0586c77d69ccddbe293626c62464749db32c1e), [`fe2229a`](https://github.com/stella/folio/commit/fe2229aedd555fe9d413f041f4e48cf2d0fe5ce0), [`59f30c0`](https://github.com/stella/folio/commit/59f30c019303f8ba42dcd6b66c8ab8c261de5f6e), [`7bda4a3`](https://github.com/stella/folio/commit/7bda4a324c98b22e107a8234eb29124ac0e26cf3), [`00c4e15`](https://github.com/stella/folio/commit/00c4e15a112034cb4de837eff873543e66f19e7b), [`41fc7f4`](https://github.com/stella/folio/commit/41fc7f485a10ff2b322b5f5f290de47f3b96dd86), [`90b3a45`](https://github.com/stella/folio/commit/90b3a45cb2336ca00fc292db3f1ea1b8b2a77fb0), [`90b3a45`](https://github.com/stella/folio/commit/90b3a45cb2336ca00fc292db3f1ea1b8b2a77fb0), [`90b3a45`](https://github.com/stella/folio/commit/90b3a45cb2336ca00fc292db3f1ea1b8b2a77fb0), [`34e6896`](https://github.com/stella/folio/commit/34e6896fe7b5f2b16c5a1be92a7b218ee43865c7), [`87369bc`](https://github.com/stella/folio/commit/87369bc6f05b4e0601991e94454d39b239d9831b), [`58111c9`](https://github.com/stella/folio/commit/58111c9992e824a398bcd13383a728a3b2702ba0), [`52cd352`](https://github.com/stella/folio/commit/52cd3521633ce1215a20972e18699ca27e1cc03c), [`3805a20`](https://github.com/stella/folio/commit/3805a20097b0e976afba5b3c609e00b28eabb622), [`5564343`](https://github.com/stella/folio/commit/5564343ad7b5d7aea23dd61d605dadea5a6177cd)]:
  - @stll/folio-vue@0.49.0

## 0.5.20

### Patch Changes

- [#5016](https://github.com/stella/folio/pull/5016) [`c5bcbbe`](https://github.com/stella/folio/commit/c5bcbbe83004285fb638ff4ae27f814ae022d18a) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Refresh the Markdown, sanitizer, editor view, Base UI, Vue, fuzzy matching and argument-reading dependencies.
- Updated dependencies [[`e51b170`](https://github.com/stella/folio/commit/e51b17021c96d53c17f9a7b4728adef119c8152a), [`87773d9`](https://github.com/stella/folio/commit/87773d9b2bcafe5c720d8ec06b6dcb26d02bd003), [`453d280`](https://github.com/stella/folio/commit/453d2809530668a48b1c35641fc4ab2573957b7c), [`8f2a3e0`](https://github.com/stella/folio/commit/8f2a3e0e865ceaa3fc6583ea1976c3aaa2a3a3fa), [`bc97fb0`](https://github.com/stella/folio/commit/bc97fb0274462ef4b4d622e98d1d5ec8e957267d), [`c5bcbbe`](https://github.com/stella/folio/commit/c5bcbbe83004285fb638ff4ae27f814ae022d18a)]:
  - @stll/folio-vue@0.48.1

## 0.5.19

### Patch Changes

- Updated dependencies [[`fb98c28`](https://github.com/stella/folio/commit/fb98c28e2aaeb654e53f410a654eadcf964ebbb7), [`fb98c28`](https://github.com/stella/folio/commit/fb98c28e2aaeb654e53f410a654eadcf964ebbb7)]:
  - @stll/folio-vue@0.48.0

## 0.5.18

### Patch Changes

- [#4958](https://github.com/stella/folio/pull/4958) [`87f4074`](https://github.com/stella/folio/commit/87f40745e98649721f43383277fdac4399076c63) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Build the Nuxt module with Bun. The package entry points and module options are unchanged.
- Updated dependencies [[`241f0fb`](https://github.com/stella/folio/commit/241f0fbeaa829bd0a007e42fd44c37534f2bfeba), [`355d72b`](https://github.com/stella/folio/commit/355d72be9e0b041749da80087b743dcd1666e096), [`4d2b080`](https://github.com/stella/folio/commit/4d2b08001022d65f2798615289009106de0c713e), [`f0e102f`](https://github.com/stella/folio/commit/f0e102f2feffcdc3845e311fa63bee4c236dd4b1), [`2b64279`](https://github.com/stella/folio/commit/2b642793df1ef437b7889088838479d1b8b096c2), [`ee09ec2`](https://github.com/stella/folio/commit/ee09ec2e78e05b737887954291a6a3753cb63f14)]:
  - @stll/folio-vue@0.47.4

## 0.5.17

### Patch Changes

- Updated dependencies [[`25f9ebc`](https://github.com/stella/folio/commit/25f9ebcf40fe69e0daca847888fc61d7e5d0ce08), [`54e46f2`](https://github.com/stella/folio/commit/54e46f2a40c7108945af48cd9cf497a31f8b2877), [`e8fa077`](https://github.com/stella/folio/commit/e8fa077f55f8f554cc050537a61b5a2d388755d6), [`c837d58`](https://github.com/stella/folio/commit/c837d58f8d607d109d9038cd1b47c7a1c184ea5e)]:
  - @stll/folio-vue@0.47.0

## 0.5.16

### Patch Changes

- Updated dependencies [[`d527964`](https://github.com/stella/folio/commit/d5279647e92d5c99dd221db00ea45fbfd97f5aeb), [`f55d415`](https://github.com/stella/folio/commit/f55d415ea72d278d0102204f45587a81f1635eb7), [`146f14f`](https://github.com/stella/folio/commit/146f14fd7949b55138f839f86703c26f959d9ba4), [`8cff089`](https://github.com/stella/folio/commit/8cff0890fbe84777c126efda1d40ebaeff880bef), [`f55d415`](https://github.com/stella/folio/commit/f55d415ea72d278d0102204f45587a81f1635eb7), [`b63b0fd`](https://github.com/stella/folio/commit/b63b0fd9b5376a29019b856cacc2565ed795804c)]:
  - @stll/folio-vue@0.46.0

## 0.5.15

### Patch Changes

- Updated dependencies [[`338d9e0`](https://github.com/stella/folio/commit/338d9e02d022c257dd6d33bc31b9e7c0a2b388be), [`338d9e0`](https://github.com/stella/folio/commit/338d9e02d022c257dd6d33bc31b9e7c0a2b388be), [`338d9e0`](https://github.com/stella/folio/commit/338d9e02d022c257dd6d33bc31b9e7c0a2b388be), [`338d9e0`](https://github.com/stella/folio/commit/338d9e02d022c257dd6d33bc31b9e7c0a2b388be), [`338d9e0`](https://github.com/stella/folio/commit/338d9e02d022c257dd6d33bc31b9e7c0a2b388be)]:
  - @stll/folio-vue@0.45.0

## 0.5.14

### Patch Changes

- Updated dependencies [[`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c), [`c192049`](https://github.com/stella/folio/commit/c192049c03b5781985ea217c8f63f2d5f115bc3c)]:
  - @stll/folio-vue@0.44.0

## 0.5.13

### Patch Changes

- Updated dependencies [[`56dd5bc`](https://github.com/stella/folio/commit/56dd5bc5f37bbcdc694f2832c1f62aede8ac2561), [`e2babc4`](https://github.com/stella/folio/commit/e2babc40280a199271d31bcf22a6cadf119a4bac), [`8c41837`](https://github.com/stella/folio/commit/8c418371e85b257589349f4f20a7b5a601ea71d8)]:
  - @stll/folio-vue@0.43.0

## 0.5.12

### Patch Changes

- [#4743](https://github.com/stella/folio/pull/4743) [`218dc67`](https://github.com/stella/folio/commit/218dc673366cfcb56e293469f8101ce4a225082d) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Limit direct UTF-8 helper dependencies to the packages and tests that import them.

- [#4689](https://github.com/stella/folio/pull/4689) [`778dc0b`](https://github.com/stella/folio/commit/778dc0b698ea3b92746a0c65cd986dfe8977cb57) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Make Yjs and y-protocols optional for standalone consumers. Hosts using the Yjs room should install both peers.
- Updated dependencies [[`1d3916e`](https://github.com/stella/folio/commit/1d3916eba0283fd8a8f424110037db27018f604a), [`211d08e`](https://github.com/stella/folio/commit/211d08e3bf5cdb5c96fef1c52c27f5b07f0b18ff), [`3915df5`](https://github.com/stella/folio/commit/3915df57c0bd2e81b777c6787e249710a53637af), [`218dc67`](https://github.com/stella/folio/commit/218dc673366cfcb56e293469f8101ce4a225082d), [`778dc0b`](https://github.com/stella/folio/commit/778dc0b698ea3b92746a0c65cd986dfe8977cb57), [`61c9b2e`](https://github.com/stella/folio/commit/61c9b2ef0d712d3b846264fd112ff85882a17684), [`14c7d87`](https://github.com/stella/folio/commit/14c7d87339f960128595c5bd18d7def318da03a8), [`3067b3b`](https://github.com/stella/folio/commit/3067b3b6ee5a43df2e655c26fe295a56135156c8), [`21682f1`](https://github.com/stella/folio/commit/21682f1299d43cc5d28e771e0fcc553604923239), [`b677ba4`](https://github.com/stella/folio/commit/b677ba453b2b5336ef5d6738c7faa1f5d8aae7b1), [`fb164f6`](https://github.com/stella/folio/commit/fb164f66cd4737d1adfe27cbb863dd852add4422)]:
  - @stll/folio-vue@0.42.0

## 0.5.11

### Patch Changes

- Updated dependencies [[`bf4e0fb`](https://github.com/stella/folio/commit/bf4e0fba4128ffd93fefc9e57757b289facdea18), [`c48f5a4`](https://github.com/stella/folio/commit/c48f5a4e8e877f6713ac314c89c7371ac999138e)]:
  - @stll/folio-vue@0.41.0

## 0.5.10

### Patch Changes

- Updated dependencies [[`1a34897`](https://github.com/stella/folio/commit/1a34897ee82a6daf4781f35637d3beca61048014)]:
  - @stll/folio-vue@0.40.0

## 0.5.9

### Patch Changes

- Updated dependencies [[`7e61cdd`](https://github.com/stella/folio/commit/7e61cdde057aa8f077908fec9b91429e3203dd42), [`d8c0e0d`](https://github.com/stella/folio/commit/d8c0e0dd109efad773b5c82d201eb82d1e0699b3)]:
  - @stll/folio-vue@0.39.0

## 0.5.8

### Patch Changes

- [#3835](https://github.com/stella/folio/pull/3835) [`b45143e`](https://github.com/stella/folio/commit/b45143ebfa46916038377ae6a4b55fdd8d94f4d7) Thanks [@jan-kubica](https://github.com/jan-kubica)! - List autoformat uses folio's own input-rule plugin, so `prosemirror-inputrules` is no longer a dependency or peer dependency. Its current releases import `prosemirror-model` without declaring it, which broke `bunx @stll/folio-cli` and other isolated installs.
- Updated dependencies [[`b45143e`](https://github.com/stella/folio/commit/b45143ebfa46916038377ae6a4b55fdd8d94f4d7)]:
  - @stll/folio-vue@0.38.2

## 0.5.7

### Patch Changes

- Updated dependencies [[`9b2c54c`](https://github.com/stella/folio/commit/9b2c54cfc112dca489b54e572ce92d26f15ec847)]:
  - @stll/folio-vue@0.38.0

## 0.5.6

### Patch Changes

- Updated dependencies [[`20a6758`](https://github.com/stella/folio/commit/20a675868bc2d721345e30bb6bf86cd219a65f1b)]:
  - @stll/folio-vue@0.37.0

## 0.5.5

### Patch Changes

- Updated dependencies [[`2d466a5`](https://github.com/stella/folio/commit/2d466a550a16b769ba7e399a76f760bcdbd72ae7), [`840ace3`](https://github.com/stella/folio/commit/840ace3cc7df15e541aa1f02465aa3765cafe8ce)]:
  - @stll/folio-vue@0.36.0

## 0.5.4

### Patch Changes

- Updated dependencies [[`de45053`](https://github.com/stella/folio/commit/de4505396914acfc6012aa934426ec30d198af04), [`d52f50f`](https://github.com/stella/folio/commit/d52f50f5d63ed2201863d5d1e3c996925c51edd8)]:
  - @stll/folio-vue@0.35.0

## 0.5.3

### Patch Changes

- Updated dependencies [[`703b52f`](https://github.com/stella/folio/commit/703b52f442ece44fcd5643608eb23dc022b21572), [`695d00f`](https://github.com/stella/folio/commit/695d00f042e4481c8c7b6d89f767a1021e58a396)]:
  - @stll/folio-vue@0.34.0

## 0.5.2

### Patch Changes

- Updated dependencies [[`baa0fa2`](https://github.com/stella/folio/commit/baa0fa2521ede665e9c7f67ba26b5d10683ad4e6), [`208ac8c`](https://github.com/stella/folio/commit/208ac8c0c7b885d00a3c5bbfa57f538f977bc3df), [`baa0fa2`](https://github.com/stella/folio/commit/baa0fa2521ede665e9c7f67ba26b5d10683ad4e6), [`6bca37f`](https://github.com/stella/folio/commit/6bca37f2e3be16501dea5113d84a2fe2e70a6e90), [`1556c3c`](https://github.com/stella/folio/commit/1556c3ccb5fd558b307cd00a97c7d56ad0305f76), [`79abf23`](https://github.com/stella/folio/commit/79abf230f731333aa49529b6736cda2f8f7ce4fa)]:
  - @stll/folio-vue@0.33.0

## 0.5.1

### Patch Changes

- Updated dependencies [[`be40a42`](https://github.com/stella/folio/commit/be40a42137141358daa5229710554f6b0ca5cb7e), [`6e287d2`](https://github.com/stella/folio/commit/6e287d2cc1472bec0fc2ba02cec13c4cc004e9e3), [`de6d5e8`](https://github.com/stella/folio/commit/de6d5e820179b3b89e71f67a5c5a138a621d2841), [`d625063`](https://github.com/stella/folio/commit/d6250635015f524f06fe7e4723a60afad3d105dd), [`a997c73`](https://github.com/stella/folio/commit/a997c738abda95a77eab183a9c79b029d5dc1ec0), [`3756d57`](https://github.com/stella/folio/commit/3756d57f71c3d542f8e4188b260dbbac3a696301), [`69928a0`](https://github.com/stella/folio/commit/69928a009138bdf7f2f7acc2f52ce02365e97bf1)]:
  - @stll/folio-vue@0.32.0

## 0.5.0

### Minor Changes

- [#3519](https://github.com/stella/folio/pull/3519) [`df2f551`](https://github.com/stella/folio/commit/df2f551e4e9067aec73675aae216d2008f3005a2) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Run every editor on the canonical session: remove the legacy session (`experimentalSession`), the Yjs fragment collaboration and its server materialization, and the `y-prosemirror` peer dependency. Collaborate through a canonical room.

### Patch Changes

- Updated dependencies [[`df2f551`](https://github.com/stella/folio/commit/df2f551e4e9067aec73675aae216d2008f3005a2)]:
  - @stll/folio-vue@0.31.0

## 0.4.9

### Patch Changes

- Updated dependencies [[`61ee58a`](https://github.com/stella/folio/commit/61ee58a482adc257fcc36650a370d3724ef0efdd)]:
  - @stll/folio-vue@0.30.0

## 0.4.8

### Patch Changes

- Updated dependencies [[`754bc50`](https://github.com/stella/folio/commit/754bc502e2a75d04b81e3490b2c6e63bd4a89d3c), [`e535690`](https://github.com/stella/folio/commit/e535690d6f25f5f20f45a952a6e1e12020d186ce), [`97b532b`](https://github.com/stella/folio/commit/97b532bf9dd2c04d37ae4b9784ebf610da7858ae), [`8cf2de1`](https://github.com/stella/folio/commit/8cf2de15e696e820a82b16f577b84a058362fb51), [`5e8f4fc`](https://github.com/stella/folio/commit/5e8f4fc1592ef3fe29e6076e9cf16305e441cc74), [`f0a4643`](https://github.com/stella/folio/commit/f0a4643f5dd0bc1dee6b70e11973daec910eaf28), [`48f3137`](https://github.com/stella/folio/commit/48f3137f7d430d4286ecaf1a89c389daccfffade), [`b542508`](https://github.com/stella/folio/commit/b5425080f8da87c402d21d661ec0185afbdd1188), [`4fdd329`](https://github.com/stella/folio/commit/4fdd32901ffd192e9031015e9783d26066ab6072), [`fbd8288`](https://github.com/stella/folio/commit/fbd8288eb600d7cc9e68f38007340906be97044e), [`1eaf6af`](https://github.com/stella/folio/commit/1eaf6af24a49f63f8a7e31aa9a061992a44e9b4b), [`2fef92b`](https://github.com/stella/folio/commit/2fef92bfdf5090f46aae8521af78eb294b2329b4), [`81fbd40`](https://github.com/stella/folio/commit/81fbd4009b684bb742aa546ac8b950235f80c1f2), [`53f3f57`](https://github.com/stella/folio/commit/53f3f57b7a17f5384cc564e10655e3c4ee454f75), [`d4430c2`](https://github.com/stella/folio/commit/d4430c24b539a0f78144eb599cc5f4639d0ed745), [`310b4d1`](https://github.com/stella/folio/commit/310b4d1aa35f6af6f2eec1a0b96f161bd49a01b3), [`540a165`](https://github.com/stella/folio/commit/540a1652272029406b0d06270b6d65144d3baa22), [`f2bfd2b`](https://github.com/stella/folio/commit/f2bfd2b0499b65ed581ed855a29a84b0f3cd9b1b), [`8f1d3b9`](https://github.com/stella/folio/commit/8f1d3b90081a2705f5a087785725ce4d4d373da7), [`b23e204`](https://github.com/stella/folio/commit/b23e20470e904c532e29b92fb2eadb7080e47f0d), [`d984d79`](https://github.com/stella/folio/commit/d984d79235ac9b66058b6ca73d396c9d1674cb3e), [`6a909b6`](https://github.com/stella/folio/commit/6a909b696a74285339bfad1ff8832f7f8658d645), [`18a8580`](https://github.com/stella/folio/commit/18a85802e24393becf6ce52827474712e4621298), [`23229cc`](https://github.com/stella/folio/commit/23229ccc27efeeb571d2d532dd14bcb32c5a9752), [`29c388f`](https://github.com/stella/folio/commit/29c388fa62102e3f2eade93a5b7582e3c61262ea), [`1212c0b`](https://github.com/stella/folio/commit/1212c0bcb7b03c585300b72fead8cdb95518048c), [`87b0335`](https://github.com/stella/folio/commit/87b03356c500962799b79183f174f9b4552a2ec1), [`da26dc3`](https://github.com/stella/folio/commit/da26dc3a553b717872f841ea3a1ec9fb72985b67), [`36fcfa0`](https://github.com/stella/folio/commit/36fcfa0cabd5202423049254ad57e7225edf1389), [`ba9c2b1`](https://github.com/stella/folio/commit/ba9c2b179508af9ced7ed3dec0f6268d54b54552), [`76c535f`](https://github.com/stella/folio/commit/76c535f54056197ffa2916026867ebc6c1b689e4), [`187edb9`](https://github.com/stella/folio/commit/187edb9457236db6f0bd25830b201918a7dd43d1), [`92ce1e9`](https://github.com/stella/folio/commit/92ce1e943a2c450221ba145f3af2807876231c0e), [`42c58ae`](https://github.com/stella/folio/commit/42c58ae8cdd7d7da1970265e85791aa8a8809606), [`f06880c`](https://github.com/stella/folio/commit/f06880c12f60cf05ee84f9096fc65821ef9039f0), [`863c79e`](https://github.com/stella/folio/commit/863c79ec7cc3a1f346b298a81b293521daa0aea7)]:
  - @stll/folio-vue@0.29.0

## 0.4.7

### Patch Changes

- Updated dependencies [[`755cce9`](https://github.com/stella/folio/commit/755cce92e7620d14e622e0662454b713148d60c7), [`bb3018d`](https://github.com/stella/folio/commit/bb3018d5a43926c0ba2d8760e56a05724089b823), [`0ee8fd2`](https://github.com/stella/folio/commit/0ee8fd28ae058e4c1473998d821fa09e085cb3d4), [`d3dc5fd`](https://github.com/stella/folio/commit/d3dc5fd1558727fe8974dbb01931735aa3f6cee0)]:
  - @stll/folio-vue@0.28.0

## 0.4.6

### Patch Changes

- Updated dependencies [[`7c5b076`](https://github.com/stella/folio/commit/7c5b076d831d87d35fb9e6a22030bef203db5d2e), [`cc84835`](https://github.com/stella/folio/commit/cc848351e138578102fad27dfa422ba48dc0d595)]:
  - @stll/folio-vue@0.27.0

## 0.4.5

### Patch Changes

- Updated dependencies [[`28dab55`](https://github.com/stella/folio/commit/28dab5569647efe7907960de4dc6f47ed4976d9f)]:
  - @stll/utf8-boundaries@0.2.0
  - @stll/folio-vue@0.26.4

## 0.4.4

### Patch Changes

- Updated dependencies [[`f963237`](https://github.com/stella/folio/commit/f963237b6ec7e3d22ec56119ba21369202e2c5c8)]:
  - @stll/utf8-boundaries@0.1.2
  - @stll/folio-vue@0.26.2

## 0.4.3

### Patch Changes

- [#1973](https://github.com/stella/folio/pull/1973) [`f64a269`](https://github.com/stella/folio/commit/f64a26912cbf8807ae5f561a129d7d1cf667ac1b) Thanks [@dependabot](https://github.com/apps/dependabot)! - Update runtime dependencies.

- [#2045](https://github.com/stella/folio/pull/2045) [`33e359b`](https://github.com/stella/folio/commit/33e359b3393d23e4449787f1495185ca581eedfd) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Require Nuxt 4.6.2 or later.
- Updated dependencies [[`f64a269`](https://github.com/stella/folio/commit/f64a26912cbf8807ae5f561a129d7d1cf667ac1b), [`a391e52`](https://github.com/stella/folio/commit/a391e52e33801e36395dae16c6359a2fc402132e), [`1901bd6`](https://github.com/stella/folio/commit/1901bd6b3f8d19f0e4c540766b2a58137a85af29), [`08c1f63`](https://github.com/stella/folio/commit/08c1f6318d2afbc54dd48cf218b9670707d9bdbe), [`d22d507`](https://github.com/stella/folio/commit/d22d507e44ab28d088ca9a8e1e6b2407f5699b11), [`afa6257`](https://github.com/stella/folio/commit/afa62578002fd5ee8ffcb5ea02cc5be31cea936f), [`cc75df8`](https://github.com/stella/folio/commit/cc75df8d249a182573f300b3756696c686430936), [`bb348b9`](https://github.com/stella/folio/commit/bb348b9a32bcc24d4013c581958ab93742f579dd), [`baf7372`](https://github.com/stella/folio/commit/baf7372c8d5be0ad5ec4ced556cb963d1557a251), [`20ee7f4`](https://github.com/stella/folio/commit/20ee7f4e19b0d4e3f47a8d72351ea9d288a5dcb2)]:
  - @stll/folio-vue@0.26.1
  - @stll/utf8-boundaries@0.1.1

## 0.4.2

### Patch Changes

- Updated dependencies [[`ab4c4cf`](https://github.com/stella/folio/commit/ab4c4cfcbc3ec84edae7ed2ca64dd8d95ff16f54), [`ab4c4cf`](https://github.com/stella/folio/commit/ab4c4cfcbc3ec84edae7ed2ca64dd8d95ff16f54), [`ab4c4cf`](https://github.com/stella/folio/commit/ab4c4cfcbc3ec84edae7ed2ca64dd8d95ff16f54), [`ab4c4cf`](https://github.com/stella/folio/commit/ab4c4cfcbc3ec84edae7ed2ca64dd8d95ff16f54), [`ab4c4cf`](https://github.com/stella/folio/commit/ab4c4cfcbc3ec84edae7ed2ca64dd8d95ff16f54)]:
  - @stll/folio-vue@0.26.0

## 0.4.1

### Patch Changes

- [#1705](https://github.com/stella/folio/pull/1705) [`7fbd519`](https://github.com/stella/folio/commit/7fbd519345dd2e3ca3c09eeb0c116e059064aecb) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Saving could corrupt astral characters such as emoji at 16 KiB boundaries inside document XML parts. Upgrade to keep them intact.

- [#1696](https://github.com/stella/folio/pull/1696) [`82ea0f0`](https://github.com/stella/folio/commit/82ea0f074f59d5e735d02d207462e18dac97fba3) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Declare dependencies required by the published declarations and runtime dependency peers.

- [#1696](https://github.com/stella/folio/pull/1696) [`82ea0f0`](https://github.com/stella/folio/commit/82ea0f074f59d5e735d02d207462e18dac97fba3) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Declare the required host peers of runtime workspace dependencies.
- Updated dependencies [[`7fbd519`](https://github.com/stella/folio/commit/7fbd519345dd2e3ca3c09eeb0c116e059064aecb), [`82ea0f0`](https://github.com/stella/folio/commit/82ea0f074f59d5e735d02d207462e18dac97fba3), [`82ea0f0`](https://github.com/stella/folio/commit/82ea0f074f59d5e735d02d207462e18dac97fba3), [`82ea0f0`](https://github.com/stella/folio/commit/82ea0f074f59d5e735d02d207462e18dac97fba3), [`087e009`](https://github.com/stella/folio/commit/087e009673cceee4a6e1166b99d208707e93e3e4)]:
  - @stll/utf8-boundaries@0.1.0
  - @stll/folio-vue@0.25.0

## 0.4.0

### Minor Changes

- [#1700](https://github.com/stella/folio/pull/1700) [`9fa8044`](https://github.com/stella/folio/commit/9fa80447218a28f0822a7dd43b9ed703630835be) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Require host-managed ProseMirror and Yjs peers; isolate editor keys, shortcuts, styles, and fonts while preserving plugin state access across module evaluations.

### Patch Changes

- Updated dependencies [[`9fa8044`](https://github.com/stella/folio/commit/9fa80447218a28f0822a7dd43b9ed703630835be)]:
  - @stll/folio-vue@0.24.0

## 0.3.20

### Patch Changes

- Updated dependencies [[`f0681f8`](https://github.com/stella/folio/commit/f0681f8330158505379e5ed8cc7c7b4c2c7eea76)]:
  - @stll/folio-vue@0.23.0

## 0.3.19

### Patch Changes

- [#1564](https://github.com/stella/folio/pull/1564) [`1a2a8da`](https://github.com/stella/folio/commit/1a2a8da9cf0b04f73f024f096288b7449c6874c4) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Require prosemirror-view 1.42.6 or later (GHSA-c8x8-7fp4-3x9w) and, in folio-core, DOMPurify 3.4.16 or later.
- Updated dependencies [[`0bff91e`](https://github.com/stella/folio/commit/0bff91e2ad29558196660ee48004d0dedffbab7a), [`57ed3d6`](https://github.com/stella/folio/commit/57ed3d6263fc2f8869bfae01f5f7cf60a7d85e94), [`b746a0d`](https://github.com/stella/folio/commit/b746a0d300c3c7418be8382a6ee97097eda3b7ec), [`7565793`](https://github.com/stella/folio/commit/756579312a2aadda47cf01704a57be1bea6cdf40), [`1a2a8da`](https://github.com/stella/folio/commit/1a2a8da9cf0b04f73f024f096288b7449c6874c4)]:
  - @stll/folio-vue@0.22.1

## 0.3.18

### Patch Changes

- Updated dependencies [[`e719a0b`](https://github.com/stella/folio/commit/e719a0bebee7ba1baa8685a5f98c6fc3c5b0afd8), [`0e57245`](https://github.com/stella/folio/commit/0e5724534d895f2cd2293b4e7c72b4cfdb1fb791), [`2f9695f`](https://github.com/stella/folio/commit/2f9695f96f282239d6cc6b46791606c1faa15bff), [`1c0afab`](https://github.com/stella/folio/commit/1c0afabf0030766048d1eb5a1527aaac09c892a6), [`2fafe42`](https://github.com/stella/folio/commit/2fafe426a9abaa9fd19ed0c01ca39c5431db2c5c), [`0e57245`](https://github.com/stella/folio/commit/0e5724534d895f2cd2293b4e7c72b4cfdb1fb791), [`e719a0b`](https://github.com/stella/folio/commit/e719a0bebee7ba1baa8685a5f98c6fc3c5b0afd8)]:
  - @stll/folio-vue@0.22.0

## 0.3.17

### Patch Changes

- Updated dependencies [[`a4cf2c1`](https://github.com/stella/folio/commit/a4cf2c142751ab7105b1ea6a7ffc19025ab38048), [`1312bc3`](https://github.com/stella/folio/commit/1312bc3156d1de94212429017172b1f5506ec49d), [`44da9c9`](https://github.com/stella/folio/commit/44da9c97c69ae6dd6234305af1ce22eb111730a7), [`547de48`](https://github.com/stella/folio/commit/547de4854b95c0af7074588906c36439dae43439), [`2c83cb1`](https://github.com/stella/folio/commit/2c83cb1ac28591efe7db3b84f0391995c1f6465e), [`e16ad54`](https://github.com/stella/folio/commit/e16ad543491ea803845cba7af9803439955a7f51), [`1ef5ebe`](https://github.com/stella/folio/commit/1ef5ebee9c56db416bd7492eb48b27a2440265a7), [`84f5446`](https://github.com/stella/folio/commit/84f5446f943f0a4ee83abde717b73ab3d1018969), [`71fc5f1`](https://github.com/stella/folio/commit/71fc5f13562cc0eadfc09edef7c11c3946864bc1), [`09127a4`](https://github.com/stella/folio/commit/09127a45ee2100314dfa721c91b3a57bfa7bf7e6), [`d682c9c`](https://github.com/stella/folio/commit/d682c9c6798af9d4036b8469ab0f73202bbbd719)]:
  - @stll/folio-vue@0.21.0

## 0.3.16

### Patch Changes

- Updated dependencies [[`1fe6f3b`](https://github.com/stella/folio/commit/1fe6f3bfe4f2afc22cbed6bc3fe34ed61128e9a3)]:
  - @stll/folio-vue@0.20.0

## 0.3.15

### Patch Changes

- Updated dependencies [[`669fdbe`](https://github.com/stella/folio/commit/669fdbe07a648ff3737d68f51da596c345d57516)]:
  - @stll/folio-vue@0.19.0

## 0.3.14

### Patch Changes

- Updated dependencies [[`13d3f50`](https://github.com/stella/folio/commit/13d3f50278f2d6cb9553004b38a0ebe0f611f480), [`8f26a09`](https://github.com/stella/folio/commit/8f26a09ca39f764ac2d99bb3ad8dd01a3377e7d3), [`48959b9`](https://github.com/stella/folio/commit/48959b925274492499f2ba85097d77e09c50d53f), [`5a0b642`](https://github.com/stella/folio/commit/5a0b6424bded9be47e878135732506efbb291353)]:
  - @stll/folio-vue@0.18.0

## 0.3.13

### Patch Changes

- Updated dependencies [[`ee366fb`](https://github.com/stella/folio/commit/ee366fb1ce350813568dc54d285d89d19ab13ed3)]:
  - @stll/folio-vue@0.17.0

## 0.3.12

### Patch Changes

- Updated dependencies [[`411e081`](https://github.com/stella/folio/commit/411e081c0ed8ee19f8d69b470a7b90c21f57e188)]:
  - @stll/folio-vue@0.16.0

## 0.3.11

### Patch Changes

- Updated dependencies [[`9d63dfe`](https://github.com/stella/folio/commit/9d63dfec2846df376084e6dd756b0e0d7982d909)]:
  - @stll/folio-vue@0.15.0

## 0.3.10

### Patch Changes

- Updated dependencies [[`627e8bc`](https://github.com/stella/folio/commit/627e8bc24cb79f1ec8643150cf90d3fbe2c2cf0d), [`9b3defa`](https://github.com/stella/folio/commit/9b3defaa25d805b04143fa174a7d142860db7c21)]:
  - @stll/folio-vue@0.14.0

## 0.3.9

### Patch Changes

- Updated dependencies [[`8bd6ea8`](https://github.com/stella/folio/commit/8bd6ea8c31b66e30143b8f28a050032c09ebeff1)]:
  - @stll/folio-vue@0.13.0

## 0.3.8

### Patch Changes

- Updated dependencies [[`d6c389e`](https://github.com/stella/folio/commit/d6c389ef5082c58f1bb68c4b0d2a4d6364ddf79f)]:
  - @stll/folio-vue@0.12.0

## 0.3.7

### Patch Changes

- [#412](https://github.com/stella/folio/pull/412) [`21274be`](https://github.com/stella/folio/commit/21274be83afaadc9d28053c87b5ea84ea619c491) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Add a first-class suggestion layer to tracked changes. AI-proposed edits can be
  applied with the new `"suggested"` apply mode: they render with the
  tracked-change grammar but a dotted stroke and a dedicated hue, and are always
  stripped from serialized DOCX output until accepted. Accepting a suggestion
  converts it into a normal tracked change authored by the accepting user (or, for
  a whole inserted table, applies it directly since OOXML has no tracked
  representation for it); rejecting inverse-applies it.

  Suggested mode covers inline text/format operations (`replaceInBlock`,
  `replaceRange`, `formatRange`) and block/table structural operations
  (`insertAfterBlock`, `insertBeforeBlock`, `replaceBlock`, `deleteBlock`,
  `insertSignatureTable`, `insertTableRow`, `deleteTableRow`, `insertTableColumn`,
  `deleteTableColumn`). Whole-node inserts are stripped entirely; suggested
  deletes serialize as though they never happened; the strip is the single
  `fromProseDoc`/`extractBlocks` boundary every serialization path funnels through.
  Cell merge/split and comment operations remain `unsupportedMode`.

  New core commands (`getSuggestions`, `acceptSuggestion`, `acceptAllSuggestions`,
  `rejectSuggestion`, `rejectAllSuggestions`, `findSuggestionRange`) and
  editor-ref methods (`getSuggestions`, `acceptSuggestion` returning
  `{ accepted, appliedAs }`, `rejectSuggestion`, `scrollToSuggestion`) expose the
  layer to hosts; `getSuggestions` reports each suggestion's kinds and `appliedAs`
  (`"tracked"` vs `"direct"`). The React and Vue adapters expose the same ref
  surface (the Nuxt module re-exports it).

  Tracked changes also gain an optional `initials` field, carried through the
  model and the ProseMirror marks/node attrs for UI attribution (hover, accept
  authoring). It is intentionally NOT serialized onto `w:ins`/`w:del`/`w:*PrChange`
  or table row/cell markers — `w:initials` is not part of ECMA-376
  `CT_TrackChange`, so output stays schema-strict — but the parser remains tolerant
  of it if an external document supplies one.

- Updated dependencies [[`a47ee19`](https://github.com/stella/folio/commit/a47ee197d1c4a5abb47efb053d7c674c71074af5), [`a47ee19`](https://github.com/stella/folio/commit/a47ee197d1c4a5abb47efb053d7c674c71074af5), [`a47ee19`](https://github.com/stella/folio/commit/a47ee197d1c4a5abb47efb053d7c674c71074af5), [`21274be`](https://github.com/stella/folio/commit/21274be83afaadc9d28053c87b5ea84ea619c491)]:
  - @stll/folio-vue@0.11.0

## 0.3.6

### Patch Changes

- [#370](https://github.com/stella/folio/pull/370) [`45f1af9`](https://github.com/stella/folio/commit/45f1af998990c28fb82d9b22c76fcd1af90e9e2b) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Honor inherited locales and add reactive light, dark, and system color-mode providers.

- Updated dependencies [[`0056754`](https://github.com/stella/folio/commit/0056754d22202cf27e9cd734305b10e24cc8d899), [`f04bde1`](https://github.com/stella/folio/commit/f04bde1f25af45e7155c469255c900b242cd1f32), [`9648f04`](https://github.com/stella/folio/commit/9648f0406724b1f7f4478746f2a335162bb15bfc), [`930ffc8`](https://github.com/stella/folio/commit/930ffc8dc06604bd5279405f8d20bb720dc9673f), [`354b449`](https://github.com/stella/folio/commit/354b449f7f74f182c02b69eacb6c8eaaa193f483), [`908861b`](https://github.com/stella/folio/commit/908861ba38d1277d39bd50457dcdea14f0b45b91), [`d20fb9f`](https://github.com/stella/folio/commit/d20fb9fc7ae0777077e7daf5931539e63a6672cf), [`997f0c1`](https://github.com/stella/folio/commit/997f0c12d4418239ebd86e9b20d2058f71cbf0e1), [`a56ce7d`](https://github.com/stella/folio/commit/a56ce7d0018948e1e78a3139a00577e3c7858d09), [`2499909`](https://github.com/stella/folio/commit/24999097e3ad8f59a4a76b27fe96ea56bf247b1a), [`45f1af9`](https://github.com/stella/folio/commit/45f1af998990c28fb82d9b22c76fcd1af90e9e2b), [`1d90ce1`](https://github.com/stella/folio/commit/1d90ce1f6f4d3a2774c9e666b243254e6d835f1c), [`4d49285`](https://github.com/stella/folio/commit/4d4928544738a070bcc3b2053a89a0862b8477af)]:
  - @stll/folio-vue@0.10.0

## 0.3.5

### Patch Changes

- Updated dependencies [[`10f395e`](https://github.com/stella/folio/commit/10f395e216668f4a6779aa652f0d0b783e838f31), [`f2abf34`](https://github.com/stella/folio/commit/f2abf34f20e32d1094f4459ab633720e9712e439), [`fa23331`](https://github.com/stella/folio/commit/fa233311ff79811818ce11bab7f9854097698c93), [`860a894`](https://github.com/stella/folio/commit/860a894e4ffe94c1492a04db8aa7fc9736f097df), [`8c73d03`](https://github.com/stella/folio/commit/8c73d0351fbe69bb56944bbd0e33751f8f6c382d)]:
  - @stll/folio-vue@0.9.0

## 0.3.4

### Patch Changes

- Updated dependencies [[`d53ceb4`](https://github.com/stella/folio/commit/d53ceb49b8923780335f5cfdb61f9301f6c56c32), [`9972201`](https://github.com/stella/folio/commit/99722013cdbf2320a0ca90e673a2716d12c91030)]:
  - @stll/folio-vue@0.8.0

## 0.3.3

### Patch Changes

- Updated dependencies [[`b8373b8`](https://github.com/stella/folio/commit/b8373b85cb1c321f7d3b698902567d81134b44b5), [`8c1bff7`](https://github.com/stella/folio/commit/8c1bff7af7e8a80142b6a97988245b2bafc3718a)]:
  - @stll/folio-vue@0.7.0

## 0.3.2

### Patch Changes

- Updated dependencies [[`e2e8b99`](https://github.com/stella/folio/commit/e2e8b99ea804c7446dda7fbed13a758032981a39), [`d4aa05d`](https://github.com/stella/folio/commit/d4aa05d46546c109ffd05eb7b98460491ad7a5b9)]:
  - @stll/folio-vue@0.6.0

## 0.3.1

### Patch Changes

- Updated dependencies [[`2234792`](https://github.com/stella/folio/commit/223479229acfa7f51185cf18408528a0e3df9790), [`95aca77`](https://github.com/stella/folio/commit/95aca7790f864974de8857b23e25ffcf732ead89), [`8f0701e`](https://github.com/stella/folio/commit/8f0701ed1f2b527ba21820f71a82c623b473d322), [`f6d6a7c`](https://github.com/stella/folio/commit/f6d6a7caab18a10b354e60dcae845d77f3a7d8a0), [`502f114`](https://github.com/stella/folio/commit/502f1140ba3fedb6b15544c85c1244ca50d0c28c), [`fbaed88`](https://github.com/stella/folio/commit/fbaed88a605dd796795a221c61390448e8e77736), [`a50ac51`](https://github.com/stella/folio/commit/a50ac516ef17bf152b842603fe14bee9572bbb80)]:
  - @stll/folio-vue@0.5.0

## 0.3.0

### Minor Changes

- [#91](https://github.com/stella/folio/pull/91) [`521879e`](https://github.com/stella/folio/commit/521879e5b3db5c91e8a68dec0de14e31cc964557) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Add Vue dialog parity for watermark, insert image, paste special, and split cell workflows, and auto-register Vue dialogs in Nuxt.

### Patch Changes

- Updated dependencies [[`521879e`](https://github.com/stella/folio/commit/521879e5b3db5c91e8a68dec0de14e31cc964557)]:
  - @stll/folio-vue@0.4.0

## 0.2.0

### Minor Changes

- [#61](https://github.com/stella/folio/pull/61) [`3900c6b`](https://github.com/stella/folio/commit/3900c6b83e7062d3204922ba2d88adb0c474f064) Thanks [@jan-kubica](https://github.com/jan-kubica)! - Add `@stll/folio-nuxt`, a Nuxt 3 & 4 module wrapping `@stll/folio-vue`. It
  auto-imports an SSR-safe, client-only `<DocxEditor>` component and the public Vue
  composables, injects the editor stylesheet, and forces the editor packages
  through Vite's dependency optimizer. Configurable via the `docxEditor` key
  (`prefix`, `injectStyles`).

### Patch Changes

- Updated dependencies [[`439a8ea`](https://github.com/stella/folio/commit/439a8ea12227aafc49e99693755fc03577d4b54c), [`9f00464`](https://github.com/stella/folio/commit/9f004647fab87faab214a7fbdd6a1543810f2e79), [`99c96c2`](https://github.com/stella/folio/commit/99c96c25d11f3f9eaa23c0906efcf5919ad2a8d9), [`b5013db`](https://github.com/stella/folio/commit/b5013db726f806cdd0df4eae81dfac974b756e70), [`2505ac6`](https://github.com/stella/folio/commit/2505ac6682aafb99c00ea079accfd6001550d95a), [`d2a3408`](https://github.com/stella/folio/commit/d2a34089a0e019ebf3df67afc8fbb40489d117db), [`ce39713`](https://github.com/stella/folio/commit/ce397130771ec8f1271b7d0cfde9e6dc0367e857), [`e38aa31`](https://github.com/stella/folio/commit/e38aa31f69207cae8f382a91a6452e444304c6f1), [`a45911c`](https://github.com/stella/folio/commit/a45911c27b527c09d6a1bdfa376e8dcad2a2e08d), [`ea1ff9d`](https://github.com/stella/folio/commit/ea1ff9d0fb8d93a5fc43d1bc9a353b6955207283), [`34c4f0b`](https://github.com/stella/folio/commit/34c4f0bfa460d8c5757008ca2434972f089e1fb8), [`b2ecfa9`](https://github.com/stella/folio/commit/b2ecfa973ebf45cfed426501fd57abb0d64cb439), [`f36f171`](https://github.com/stella/folio/commit/f36f171def307d41c5386291f82e7f4889a348ac), [`94da1d4`](https://github.com/stella/folio/commit/94da1d404ac41c03161a7c9209182d5acab16d9e), [`3900c6b`](https://github.com/stella/folio/commit/3900c6b83e7062d3204922ba2d88adb0c474f064), [`5f81c95`](https://github.com/stella/folio/commit/5f81c95a1673f0884e1078ec1bf99283680a5318), [`b249376`](https://github.com/stella/folio/commit/b2493769f956d5f4901f6a297d4d4678ac97ba7d), [`d1ac0db`](https://github.com/stella/folio/commit/d1ac0dbb16ccd429a693f7f8ab0754a87d059bf5)]:
  - @stll/folio-vue@0.3.0
