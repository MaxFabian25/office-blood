/** Does the work of `dist/checks.wasm` in a Worker of Cloudflare, which gets the module compiled. */
import input from "./input.bin";
import workbook from "./workbook.bin";
import kernel from "./checks.wasm";
import { callKernel, sha256 } from "./kernel.ts";

export default {
  async test() {
    const fresh = callKernel(kernel, "check_new", new Uint8Array());
    const changed = callKernel(kernel, "check_changed", new Uint8Array(input));
    const edited = callKernel(kernel, "check_edited", new Uint8Array(workbook));
    const written = callKernel(kernel, "check_written", new Uint8Array());
    const deckNew = callKernel(kernel, "check_deck_new", new Uint8Array());
    console.log(`new ${await sha256(fresh)}`);
    console.log(`written ${await sha256(written)}`);
    console.log(`edited ${await sha256(edited)}`);
    console.log(`changed ${await sha256(changed)}`);
    console.log(`deck_new ${await sha256(deckNew)}`);
  },
};
