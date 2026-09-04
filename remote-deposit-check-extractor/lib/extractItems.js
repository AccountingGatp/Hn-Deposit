const Anthropic = require("@anthropic-ai/sdk");

const MODEL = process.env.ANTHROPIC_MODEL || "claude-sonnet-5";

// Forcing a tool call (instead of asking for free-text/JSON-in-prose) is what
// makes the output parseable every time - no more "the model wrapped its
// JSON in a sentence" failures.
const RECORD_ITEMS_TOOL = {
  name: "record_deposit_items",
  description:
    "Record every individual negotiable check or money order actually being deposited in this scan - not every dollar figure that appears in the document.",
  input_schema: {
    type: "object",
    properties: {
      items: {
        type: "array",
        description:
          "One entry per physical check or money order that is being deposited, in the order it appears in the document. Do NOT create an entry for a back/endorsement page, an EOB/remittance-advice cover page, a claims-detail table, or any other paperwork that merely restates or is stapled alongside a check already recorded.",
        items: {
          type: "object",
          properties: {
            page: {
              type: "integer",
              description:
                "1-based page number of the page showing the actual negotiable check/money order itself (the bank-draft-style document with a bank name, a signature line, and a MICR line of numbers along the bottom) - not an EOB cover page.",
            },
            type: {
              type: "string",
              enum: ["check", "money_order", "other"],
            },
            number: {
              type: "string",
              description:
                "The check/money-order number exactly as printed on the item itself, usually next to 'No.' in the top right (it may include a bank fractional prefix like '26-61655595'). Prefer this printed form over any zero-padded restatement of the same number on an accompanying EOB or remittance page (e.g. prefer '26-61655595' over '0061655595' if both refer to the same check). It is NOT the bank routing number and NOT the account number from the MICR line.",
            },
            amount: {
              type: "number",
              description:
                "The dollar amount printed in the courtesy-amount box on the check/money-order itself (as a plain number, e.g. 81.10). Never take this from a claims/benefits detail table - those contain unrelated charge, allowed-amount, and payment figures for the underlying insurance claims, not the deposit amount.",
            },
            confidence: {
              type: "string",
              enum: ["high", "low"],
              description: "\"low\" if the number or amount is handwritten, smudged, or otherwise hard to read with certainty.",
            },
            note: {
              type: "string",
              description: "Optional short note, e.g. what makes the reading uncertain.",
            },
          },
          required: ["page", "type", "number", "amount", "confidence"],
        },
      },
    },
    required: ["items"],
  },
};

function buildPrompt({ label, expectedTotal, correction }) {
  let prompt = `This PDF is a scanned remote-deposit batch${label ? ` labeled "${label}"` : ""}. It contains images of one or more checks and/or money orders being deposited, each of which is a bank-draft-style document with a bank name, a "Pay to the order of" line, a signature, a dollar amount box, and a MICR line of numbers along the bottom.

These items commonly arrive bundled with extra paperwork that is NOT itself a check or money order and must never generate a line item or contribute a dollar figure:
- A blank/endorsement back page.
- Insurance paperwork: an "Explanation of Benefits" or remittance-advice cover page (often marked "THIS IS NOT A BILL"), multi-page claims-detail tables full of unrelated dollar figures (charges, allowed amounts, copays, benefits payable for individual patient claims), and general appeals-procedure boilerplate pages.
- Internal office paperwork: a handwritten "Patient Payment Log" or cash-reconciliation sheet listing multiple unrelated patient names and dollar amounts (cash/credit-card/check columns) - this is a front-desk log, not a deposited item, even though it may list a "check#" or dollar figures of its own.
- Any envelope, cover letter, or notice page.
All such paperwork belongs to whichever check or money order it is physically stapled/scanned next to - even if it restates that item's number or amount (sometimes in a different format, e.g. zero-padded) - and must never be read as a separate item or as the source of an amount.

Rules for reading it:
1. Record exactly ONE item per physical check or money order actually present - identify it by finding the bank-draft-style document itself (or, for a money order, the money-order form itself). Do not create a line for any of the accompanying-paperwork types listed above, even when they mention a check number or dollar amount.
2. The "number" field is the check/money-order number printed on the item itself (see schema notes on preferring the check's own printed form). It is NOT the bank routing number and NOT the account number from the MICR line, and it is NOT an unrelated "Check#" or "Auth Number" column entry from a patient payment log.
3. The "amount" field is only the dollar figure printed/written in the courtesy amount box on the check/money order itself - never a figure pulled from a claims/benefits table, a patient payment log, or any other accompanying page.
4. Go through every page of the document so no check is missed, but remember step 1: many pages belong to paperwork around a check you've already recorded, not to a new item.
5. Do not guess a date from the check; dates are not needed.`;

  if (expectedTotal != null) {
    prompt += `\n\nSelf-check: the amounts of all items you record MUST sum to exactly $${expectedTotal.toFixed(
      2
    )} (this total is independently known to be correct). Before finalizing, add up your extracted amounts and compare - if they don't match, re-examine whether you double-counted a check's accompanying paperwork (EOB, claims table, patient payment log, etc.) as a separate item, pulled an amount from paperwork instead of a check's own amount box, missed an item entirely, or misread a digit, and correct it.`;
  }

  if (correction) {
    prompt += `\n\nA previous attempt at this document extracted items totaling $${correction.previousTotal.toFixed(
      2
    )}, which does not match the expected $${correction.expectedTotal.toFixed(
      2
    )}. Look very carefully at every item's amount and at whether any item was missed or double-counted, then record the corrected, complete list.`;
  }

  prompt += `\n\nCall record_deposit_items with the complete list.`;
  return prompt;
}

function sumItems(items) {
  return Math.round(items.reduce((s, it) => s + Number(it.amount || 0), 0) * 100) / 100;
}

async function callClaude(client, { base64Pdf, label, expectedTotal, correction }) {
  const message = await client.messages.create({
    model: MODEL,
    max_tokens: 4096,
    tools: [RECORD_ITEMS_TOOL],
    tool_choice: { type: "tool", name: "record_deposit_items" },
    messages: [
      {
        role: "user",
        content: [
          {
            type: "document",
            source: {
              type: "base64",
              media_type: "application/pdf",
              data: base64Pdf,
            },
          },
          {
            type: "text",
            text: buildPrompt({ label, expectedTotal, correction }),
          },
        ],
      },
    ],
  });

  const toolUse = message.content.find(
    (block) => block.type === "tool_use" && block.name === "record_deposit_items"
  );
  if (!toolUse) {
    throw new Error("Model did not return structured items");
  }
  return Array.isArray(toolUse.input.items) ? toolUse.input.items : [];
}

// Extracts individual check/money-order line items from one PDF, using the
// filename-derived expected total (if any) as a self-check and re-asking the
// model once if the first pass doesn't reconcile.
async function extractItemsFromPdf({ base64Pdf, label, expectedTotal }, client) {
  const anthropic = client || new Anthropic();

  let items = await callClaude(anthropic, { base64Pdf, label, expectedTotal });
  let extractedTotal = sumItems(items);
  let reconciled = expectedTotal == null || Math.abs(extractedTotal - expectedTotal) < 0.005;
  let attempts = 1;

  if (!reconciled && expectedTotal != null) {
    items = await callClaude(anthropic, {
      base64Pdf,
      label,
      expectedTotal,
      correction: { previousTotal: extractedTotal, expectedTotal },
    });
    extractedTotal = sumItems(items);
    reconciled = Math.abs(extractedTotal - expectedTotal) < 0.005;
    attempts = 2;
  }

  return { items, extractedTotal, reconciled, attempts };
}

module.exports = { extractItemsFromPdf, sumItems, MODEL };
