/** Runs the recipe in a Worker of Cloudflare, which gets the module compiled. */
import { Office } from "office-blood";
import module from "office-blood/office.wasm";
import { runRecipe } from "./recipe.ts";

export default {
  async test() {
    const out = await runRecipe(
      Office.layer({ module, limits: { base: "worker" } }),
    );
    console.log(`answer ${JSON.stringify(out)}`);
  },
};
