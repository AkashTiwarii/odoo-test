import { CompiledFormula } from "../../formulas/compiler";
import { CommandHandler, CommandResult, CoreCommand } from "../../types/commands";
import { FormulaProvider } from "../../types/misc";

export class FormulaPlugin implements CommandHandler<CoreCommand> {
  private providers: Array<FormulaProvider["getFormulas"]> = [];

  allowDispatch(command: CoreCommand) {
    return CommandResult.Success;
  }

  beforeHandle(command: CoreCommand): void {}
  handle(command: CoreCommand): void {}
  finalize(): void {}

  static getters = ["getAllFormulas"] as const;

  addFormulaProvider(provider: FormulaProvider["getFormulas"]) {
    this.providers.push(provider);
  }

  getAllFormulas(): CompiledFormula[] {
    return this.providers.flatMap((provider) => provider());
  }
}
