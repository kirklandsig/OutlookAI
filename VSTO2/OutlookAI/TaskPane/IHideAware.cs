namespace OutlookAI.TaskPane
{
    /// <summary>A pane that has something to stop when the user hides it.</summary>
    internal interface IHideAware
    {
        void OnHidden();
    }
}
