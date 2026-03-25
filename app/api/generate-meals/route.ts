import Anthropic from "@anthropic-ai/sdk";
import { jsonSchemaOutputFormat } from "@anthropic-ai/sdk/helpers/json-schema";
import { NextResponse } from "next/server";

type MealIngredient = {
  name: string;
  qty: number;
  unit: string;
  estimated_price_aud: number;
};

type Meal = {
  name: string;
  estimated_cost_aud: number;
  calories_per_serve: number;
  ingredients: MealIngredient[];
  instructions: string[];
};

type MealPlanResponse = {
  meals: Meal[];
};

const mealPlanJsonSchema = {
  type: "object",
  additionalProperties: false,
  properties: {
    meals: {
      type: "array",
      items: {
        type: "object",
        additionalProperties: false,
        properties: {
          name: { type: "string" },
          estimated_cost_aud: { type: "number" },
          calories_per_serve: { type: "number" },
          ingredients: {
            type: "array",
            items: {
              type: "object",
              additionalProperties: false,
              properties: {
                name: { type: "string" },
                qty: { type: "number" },
                unit: { type: "string" },
                estimated_price_aud: { type: "number" },
              },
              required: ["name", "qty", "unit", "estimated_price_aud"],
            },
          },
          instructions: {
            type: "array",
            items: { type: "string" },
          },
        },
        required: [
          "name",
          "estimated_cost_aud",
          "calories_per_serve",
          "ingredients",
          "instructions",
        ],
      },
    },
  },
  required: ["meals"],
} as const;

const mealPlanJsonFormat = jsonSchemaOutputFormat(mealPlanJsonSchema);

export async function POST(req: Request) {
  try {
    const {
      budget,
      calories,
      people,
      dietary,
    }: {
      budget?: unknown;
      calories?: unknown;
      people?: unknown;
      dietary?: unknown;
    } = await req.json().catch(() => ({}));

    const budgetNum = typeof budget === "number" ? budget : Number(budget);
    const caloriesNum = typeof calories === "number" ? calories : Number(calories);
    const peopleNum = typeof people === "number" ? people : Number(people);
    const dietaryStr = typeof dietary === "string" ? dietary : "";

    if (!Number.isFinite(budgetNum) || budgetNum < 0) {
      return NextResponse.json(
        { error: "Invalid `budget`. Provide a non-negative number." },
        { status: 400 },
      );
    }
    if (!Number.isFinite(caloriesNum) || caloriesNum < 0) {
      return NextResponse.json(
        { error: "Invalid `calories`. Provide a non-negative number." },
        { status: 400 },
      );
    }
    if (!Number.isFinite(peopleNum) || peopleNum < 1) {
      return NextResponse.json(
        { error: "Invalid `people`. Provide a number >= 1." },
        { status: 400 },
      );
    }
    if (!dietaryStr) {
      return NextResponse.json(
        { error: "Invalid `dietary`. Provide a string." },
        { status: 400 },
      );
    }

    const apiKey = process.env.ANTHROPIC_API_KEY;
    if (!apiKey) {
      return NextResponse.json(
        { error: "Missing `ANTHROPIC_API_KEY` on the server." },
        { status: 500 },
      );
    }

    const anthropic = new Anthropic({ apiKey });

    // Exact prompt text from your requirements.
    const systemPrompt =
      "You are a meal planning assistant for Australian households. You must respond with only valid JSON, no other text, no markdown, no explanation.";

    const userPrompt = `Create a meal plan with 7 dinners for ${peopleNum} people. Weekly grocery budget: $${budgetNum} AUD. Daily calories per person: ${caloriesNum}. Dietary preference: ${dietaryStr}. Use ingredients available at Woolworths or Coles in Australia. Return JSON in this exact format: {meals: [{name: string, estimated_cost_aud: number, calories_per_serve: number, ingredients: [{name: string, qty: number, unit: string, estimated_price_aud: number}], instructions: [string]}]}`;

    // Use a model you have access to for your API key.
    const model = "claude-sonnet-4-6";

    const message = await anthropic.messages.parse({
      model,
      max_tokens: 5000,
      system: systemPrompt,
      messages: [{ role: "user", content: userPrompt }],
      temperature: 0,
      output_config: {
        format: mealPlanJsonFormat,
      },
    });

    if (!message.parsed_output) {
      return NextResponse.json(
        { error: "Anthropic returned no parsed meal plan." },
        { status: 500 },
      );
    }

    return NextResponse.json(message.parsed_output as MealPlanResponse);
  } catch (err) {
    let message = "Failed to generate meal plan.";
    if (err instanceof Error) {
      const raw = err.message;
      if (/structured output/i.test(raw) || /parse structured output/i.test(raw)) {
        message = "Anthropic returned an invalid meal plan payload. Please try again.";
      } else {
        message = raw;
      }
    }
    return NextResponse.json({ error: message }, { status: 500 });
  }
}

