namespace ClearPlan.Core.Constraints
{
    /// <summary>What decides about the goal table of a plan; chosen by the clinic in the settings.</summary>
    public enum ConstraintTableAssignment
    {
        /// <summary>All known details together: fractions, doses, structures and prescription code.</summary>
        Automatic,
        Prescription,
        Fractions,
        CtProtocol
    }
}
