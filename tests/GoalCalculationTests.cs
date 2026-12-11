using System;
using Sberegatel;

class GoalCalculationTests
{
    static int passed;

    static void Check(bool condition, string name)
    {
        if (!condition)
            throw new Exception("FAIL: " + name);
        passed++;
        Console.WriteLine("PASS: " + name);
    }

    static Goal CreateGoal()
    {
        return new Goal
        {
            Target = 1000.50m,
            Saved = 500.25m,
            Deadline = DateTime.Today.AddDays(10)
        };
    }

    static void ProgressCalculation()
    {
        var goal = CreateGoal();
        Check(goal.Percent == 50m,
            "Half of the target with kopecks");

        goal.Saved = 0m;
        Check(goal.Percent == 0m,
            "No savings");

        goal.Saved = 1500.75m;
        Check(goal.Percent == 100m,
            "Progress is limited to 100 percent");
        goal.Target = 0m;
        Check(goal.Percent == 0m,
            "Defensive branch avoids division by zero");
    }

    static void GoalStatus()
    {
        var goal = CreateGoal();
        Check(goal.Status == "В процессе",
            "Future deadline and incomplete target");

        goal.Saved = goal.Target;
        Check(goal.Status == "Достигнута",
            "Target has been reached");
        goal.Deadline = DateTime.Today.AddDays(-1);
        Check(goal.Status == "Достигнута",
            "Reached target has priority over deadline");

        goal.Saved = 500.25m;
        Check(goal.Status == "Срок истёк",
            "Past deadline and incomplete target");

        goal.Deadline = DateTime.Today;
        Check(goal.Status == "В процессе",
            "Today is not an expired deadline");

    }

    static void Main()
    {
        ProgressCalculation();
        GoalStatus();
        Console.WriteLine("TOTAL PASSED: " + passed);
    }
}
