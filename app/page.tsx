"use client";

import { useMemo, useState } from "react";

type DietaryPreference = "No restriction" | "Vegetarian" | "Vegan";

export default function Home() {
  const [weeklyBudgetAud, setWeeklyBudgetAud] = useState<number>(0);
  const [dailyCalories, setDailyCalories] = useState<number>(0);
  const [people, setPeople] = useState<number>(2);
  const [dietaryPreference, setDietaryPreference] =
    useState<DietaryPreference>("No restriction");

  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<unknown>(null);

  const isValid = useMemo(() => {
    if (!Number.isFinite(weeklyBudgetAud) || weeklyBudgetAud < 0) return false;
    if (!Number.isFinite(dailyCalories) || dailyCalories < 0) return false;
    if (!Number.isFinite(people) || people < 1) return false;
    return true;
  }, [weeklyBudgetAud, dailyCalories, people]);

  async function generateMealPlan() {
    setLoading(true);
    setError(null);
    setResult(null);

    try {
      const res = await fetch("/api/generate-meals", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          budget: weeklyBudgetAud,
          calories: dailyCalories,
          people,
          dietary: dietaryPreference,
        }),
      });

      if (!res.ok) {
        const text = await res.text().catch(() => "");
        throw new Error(text || `Request failed (${res.status})`);
      }

      // Expecting JSON from the API route we’ll implement next.
      const data = await res.json();
      setResult(data);
    } catch (e) {
      const message =
        e instanceof Error ? e.message : "Something went wrong.";
      setError(message);
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="min-h-[calc(100vh-0px)] bg-zinc-50 font-sans dark:bg-black">
      <main className="mx-auto w-full max-w-4xl px-4 py-10 sm:px-6">
        <div className="mb-6">
          <h1 className="text-2xl font-semibold tracking-tight text-zinc-950 dark:text-zinc-50">
            Meal Planner
          </h1>
          <p className="mt-1 text-sm text-zinc-600 dark:text-zinc-400">
            Tell us your budget and nutrition goals. We’ll generate a weekly plan.
          </p>
        </div>

        <div className="rounded-2xl border border-zinc-200 bg-white p-5 shadow-sm dark:border-zinc-800 dark:bg-zinc-950">
          <form
            className="grid grid-cols-1 gap-4 sm:grid-cols-2"
            onSubmit={(e) => {
              e.preventDefault();
              if (!isValid || loading) return;
              void generateMealPlan();
            }}
          >
            <label className="flex flex-col gap-1">
              <span className="text-sm font-medium text-zinc-800 dark:text-zinc-200">
                Weekly budget in AUD
              </span>
              <input
                className="h-10 w-full rounded-xl border border-zinc-200 bg-white px-3 text-zinc-900 outline-none ring-0 transition focus:border-zinc-400 focus:ring-2 focus:ring-zinc-200 dark:border-zinc-800 dark:bg-zinc-950 dark:text-zinc-50 dark:focus:ring-zinc-800"
                type="number"
                inputMode="decimal"
                min={0}
                step={1}
                value={weeklyBudgetAud}
                onChange={(e) => setWeeklyBudgetAud(Number(e.target.value))}
              />
            </label>

            <label className="flex flex-col gap-1">
              <span className="text-sm font-medium text-zinc-800 dark:text-zinc-200">
                Daily calories per person
              </span>
              <input
                className="h-10 w-full rounded-xl border border-zinc-200 bg-white px-3 text-zinc-900 outline-none ring-0 transition focus:border-zinc-400 focus:ring-2 focus:ring-zinc-200 dark:border-zinc-800 dark:bg-zinc-950 dark:text-zinc-50 dark:focus:ring-zinc-800"
                type="number"
                inputMode="numeric"
                min={0}
                step={50}
                value={dailyCalories}
                onChange={(e) => setDailyCalories(Number(e.target.value))}
              />
            </label>

            <label className="flex flex-col gap-1">
              <span className="text-sm font-medium text-zinc-800 dark:text-zinc-200">
                Number of people
              </span>
              <input
                className="h-10 w-full rounded-xl border border-zinc-200 bg-white px-3 text-zinc-900 outline-none ring-0 transition focus:border-zinc-400 focus:ring-2 focus:ring-zinc-200 dark:border-zinc-800 dark:bg-zinc-950 dark:text-zinc-50 dark:focus:ring-zinc-800"
                type="number"
                inputMode="numeric"
                min={1}
                step={1}
                value={people}
                onChange={(e) => setPeople(Number(e.target.value))}
              />
            </label>

            <label className="flex flex-col gap-1">
              <span className="text-sm font-medium text-zinc-800 dark:text-zinc-200">
                Dietary preference
              </span>
              <select
                className="h-10 w-full rounded-xl border border-zinc-200 bg-white px-3 text-zinc-900 outline-none ring-0 transition focus:border-zinc-400 focus:ring-2 focus:ring-zinc-200 dark:border-zinc-800 dark:bg-zinc-950 dark:text-zinc-50 dark:focus:ring-zinc-800"
                value={dietaryPreference}
                onChange={(e) =>
                  setDietaryPreference(
                    e.target.value as DietaryPreference
                  )
                }
              >
                <option value="No restriction">No restriction</option>
                <option value="Vegetarian">Vegetarian</option>
                <option value="Vegan">Vegan</option>
              </select>
            </label>

            <div className="sm:col-span-2">
              <button
                type="submit"
                disabled={!isValid || loading}
                className="inline-flex h-11 items-center justify-center gap-2 rounded-xl bg-zinc-900 px-5 text-sm font-medium text-white transition hover:bg-zinc-800 disabled:cursor-not-allowed disabled:opacity-60 dark:bg-zinc-50 dark:text-zinc-900 dark:hover:bg-zinc-200"
              >
                {loading ? (
                  <>
                    <span className="inline-block size-4 animate-spin rounded-full border-2 border-white/40 border-t-white" />
                    Generating...
                  </>
                ) : (
                  "Generate my meal plan"
                )}
              </button>
              <p className="mt-2 text-xs text-zinc-500 dark:text-zinc-400">
                We’ll call an API route to generate your plan.
              </p>
            </div>
          </form>

          {error ? (
            <div className="mt-4 rounded-xl border border-red-200 bg-red-50 p-4 text-sm text-red-700 dark:border-red-900/50 dark:bg-red-950/40 dark:text-red-200">
              <div className="font-medium">Couldn’t generate meal plan</div>
              <div className="mt-1">{error}</div>
            </div>
          ) : null}

          {result ? (
            <div className="mt-4 rounded-xl border border-zinc-200 bg-zinc-50 p-4 text-sm text-zinc-800 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-200">
              <div className="font-medium">Generated meal plan</div>
              <pre className="mt-2 whitespace-pre-wrap break-words text-xs leading-relaxed">
                {JSON.stringify(result, null, 2)}
              </pre>
            </div>
          ) : null}
        </div>
      </main>
    </div>
  );
}
