/** Runs the recipe in Node or Bun, with the module that the package finds by itself. */
import { layer } from "office-blood/node";
import { runRecipe } from "./recipe.ts";

console.log(JSON.stringify(await runRecipe(layer())));
