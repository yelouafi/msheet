/** Input has crossed ownData. Only documented legacy encodings/defaults change;
 * malformed values and unknown fields remain available to strict validation. */
export function mapLegacyNativeValidation(input: unknown): unknown {
  if (!Array.isArray(input)) return input;
  return input.map(rule => {
    if (!rule || typeof rule !== "object" || Array.isArray(rule)) return rule;
    let condition = rule.condition;
    if (condition && typeof condition === "object" && !Array.isArray(condition) && condition.kind === "number") {
      condition = {...condition};
      for (const field of ["operand", "operand2"]) {
        if (typeof condition[field] === "number") condition[field] = {kind: "literal", value: condition[field]};
      }
    }
    return {...rule, condition,
      allowBlank: rule.allowBlank === undefined ? true : rule.allowBlank,
      invalidBehavior: rule.invalidBehavior === undefined ? "reject" : rule.invalidBehavior};
  });
}
