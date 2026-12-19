using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Label = System.Windows.Forms.Label;

namespace Flow_Finder
{
    /// <summary>
    /// Adds or removes one or more Co-Owners on many flows at once.
    /// Opened from "Manage Co-Owners" when flows are ticked in the Select column.
    /// </summary>
    internal sealed class BulkCoOwnersDialog : Form
    {
        // ExecuteMultiple accepts up to 1000 requests per batch; keep batches smaller so one slow batch doesn't time out.
        private const int BatchSize = 200;

        private readonly IOrganizationService _service;
        private readonly List<KeyValuePair<Guid, string>> _flows;
        private readonly Action<string> _logInfo;
        private readonly Action<string> _logWarn;

        private ListBox lbFlows; private TextBox txtSearch; private CheckedListBox clbUsers; private Label lblUsers;
        private Button btnAdd; private Button btnRemove; private Button btnClose;

        private List<ListItem> _allUsers = new List<ListItem>();
        private readonly HashSet<Guid> _checkedUserIds = new HashSet<Guid>();
        private bool _suppressItemCheck;

        private Task _lastOperation = Task.CompletedTask;
        public Task LastOperation => _lastOperation;
        public bool ChangesMade { get; private set; } = false;

        /// <param name="flows">Flow id and display name for every flow the change applies to.</param>
        public BulkCoOwnersDialog(IOrganizationService service, IEnumerable<KeyValuePair<Guid, string>> flows, Action<string> logInfo = null, Action<string> logWarn = null)
        {
            _service = service;
            _flows = flows.ToList();
            _logInfo = logInfo ?? (_ => { });
            _logWarn = logWarn ?? (_ => { });
            Initialize();
            this.Shown += (s, e) => LoadUsers();
        }

        private void Initialize()
        {
            this.Text = $"Manage Co-Owners for {_flows.Count} flow{(_flows.Count == 1 ? "" : "s")}";
            this.Width = 720; this.Height = 480; this.StartPosition = FormStartPosition.CenterParent;
            this.MinimizeBox = false; this.MaximizeBox = false; this.FormBorderStyle = FormBorderStyle.FixedDialog;

            var lblFlows = new Label() { Left = 10, Top = 10, Width = 330, Text = $"Selected flows ({_flows.Count}):" };
            this.Controls.Add(lblFlows);
            lbFlows = new ListBox() { Left = 10, Top = 32, Width = 330, Height = 360, SelectionMode = SelectionMode.None };
            foreach (var f in _flows.OrderBy(f => f.Value)) lbFlows.Items.Add(f.Value);
            this.Controls.Add(lbFlows);

            lblUsers = new Label() { Left = 355, Top = 10, Width = 340, Text = "Users (tick one or more):" };
            this.Controls.Add(lblUsers);
            txtSearch = new TextBox() { Left = 355, Top = 32, Width = 340 };
            txtSearch.TextChanged += (s, e) => ApplyUserFilter();
            this.Controls.Add(txtSearch);
            clbUsers = new CheckedListBox() { Left = 355, Top = 60, Width = 340, Height = 250, CheckOnClick = true, IntegralHeight = false };
            clbUsers.ItemCheck += ClbUsers_ItemCheck;
            this.Controls.Add(clbUsers);

            btnAdd = new Button() { Left = 355, Top = 320, Width = 340, Text = "Add ticked users as Co-Owners on all selected flows" };
            btnAdd.Click += (s, e) => RunBulk(add: true);
            this.Controls.Add(btnAdd);
            btnRemove = new Button() { Left = 355, Top = 352, Width = 340, Text = "Remove ticked users as Co-Owners from all selected flows" };
            btnRemove.Click += (s, e) => RunBulk(add: false);
            this.Controls.Add(btnRemove);
            btnClose = new Button() { Left = 595, Top = 400, Width = 100, Text = "Close" };
            btnClose.Click += (s, e) => this.Close();
            this.Controls.Add(btnClose);
        }

        private void SetBusy(bool busy)
        {
            btnAdd.Enabled = !busy; btnRemove.Enabled = !busy; btnClose.Enabled = !busy;
            clbUsers.Enabled = !busy; txtSearch.Enabled = !busy;
        }

        private void LoadUsers()
        {
            if (IsDisposed || !IsHandleCreated) return;
            SetBusy(true);
            var busy = new BusyForm("Loading users..."); busy.Show(this);
            Task.Run(() =>
            {
                var users = new List<ListItem>();
                var q = new QueryExpression("systemuser") { ColumnSet = new ColumnSet("systemuserid", "fullname") };
                q.Criteria.AddCondition("isdisabled", ConditionOperator.Equal, false);
                q.PageInfo = new PagingInfo { Count = 5000, PageNumber = 1, ReturnTotalRecordCount = false };
                EntityCollection page;
                do
                {
                    page = _service.RetrieveMultiple(q);
                    foreach (var u in page.Entities)
                        users.Add(new ListItem { Id = u.Id, Name = u.GetAttributeValue<string>("fullname") ?? u.Id.ToString() });
                    q.PageInfo.PageNumber++;
                    q.PageInfo.PagingCookie = page.PagingCookie;
                } while (page.MoreRecords);
                return users.OrderBy(x => x.Name).ToList();
            }).ContinueWith(t =>
            {
                try { busy.Close(); } catch { /* safe cleanup */ }
                if (IsDisposed || !IsHandleCreated) return;
                SetBusy(false);
                if (t.IsFaulted)
                {
                    var msg = t.Exception?.InnerException?.Message ?? t.Exception?.Message;
                    _logWarn("Failed to load users: " + msg);
                    MessageBox.Show(this, "Failed to load users: " + msg, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                _allUsers = t.Result;
                ApplyUserFilter();
            }, TaskScheduler.FromCurrentSynchronizationContext());
        }

        private void ApplyUserFilter()
        {
            var term = txtSearch.Text?.Trim() ?? string.Empty;
            var visible = string.IsNullOrEmpty(term)
                ? _allUsers
                : _allUsers.Where(u => u.Name.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0).ToList();

            _suppressItemCheck = true;
            clbUsers.BeginUpdate();
            try
            {
                clbUsers.Items.Clear();
                foreach (var u in visible) clbUsers.Items.Add(u, _checkedUserIds.Contains(u.Id));
            }
            finally
            {
                clbUsers.EndUpdate();
                _suppressItemCheck = false;
            }
            UpdateUsersLabel();
        }

        private void ClbUsers_ItemCheck(object sender, ItemCheckEventArgs e)
        {
            if (_suppressItemCheck) return;
            if (!(clbUsers.Items[e.Index] is ListItem item)) return;
            if (e.NewValue == CheckState.Checked) _checkedUserIds.Add(item.Id);
            else _checkedUserIds.Remove(item.Id);
            UpdateUsersLabel();
        }

        private void UpdateUsersLabel()
        {
            lblUsers.Text = _checkedUserIds.Count == 0
                ? "Users (tick one or more):"
                : $"Users ({_checkedUserIds.Count} ticked):";
        }

        private void RunBulk(bool add)
        {
            var users = _allUsers.Where(u => _checkedUserIds.Contains(u.Id)).ToList();
            if (!users.Any()) { MessageBox.Show(this, "Tick at least one user first.", "Manage Co-Owners", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

            var verb = add ? "add" : "remove";
            var userText = users.Count == 1 ? users[0].Name : $"{users.Count} users";
            var confirm = MessageBox.Show(this,
                $"Do you want to {verb} {userText} as Co-Owner{(users.Count == 1 ? "" : "s")} {(add ? "on" : "from")} {_flows.Count} flow{(_flows.Count == 1 ? "" : "s")}?",
                "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (confirm != DialogResult.Yes) return;

            SetBusy(true);
            var busy = new BusyForm(add ? "Adding Co-Owners..." : "Removing Co-Owners..."); busy.Show(this);

            var bgTask = Task.Run(() => Execute(add, users));
            bgTask.ContinueWith(t =>
            {
                try { busy.Close(); } catch { /* safe cleanup */ }
                if (IsDisposed || !IsHandleCreated) return;
                SetBusy(false);

                if (t.IsFaulted)
                {
                    var msg = t.Exception?.InnerException?.Message ?? t.Exception?.Message;
                    _logWarn($"Bulk {verb} Co-Owners failed: " + msg);
                    MessageBox.Show(this, $"Failed to {verb} Co-Owners: " + msg, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                var result = t.Result;
                if (result.Succeeded > 0) ChangesMade = true;
                ShowSummary(add, result);
            }, TaskScheduler.FromCurrentSynchronizationContext());
            _lastOperation = bgTask;
        }

        private BulkResult Execute(bool add, List<ListItem> users)
        {
            var work = new List<(KeyValuePair<Guid, string> Flow, ListItem User, OrganizationRequest Request)>();
            foreach (var flow in _flows)
            {
                foreach (var user in users)
                {
                    var target = new EntityReference("workflow", flow.Key);
                    var principal = new EntityReference("systemuser", user.Id);
                    OrganizationRequest req = add
                        ? (OrganizationRequest)new GrantAccessRequest
                        {
                            Target = target,
                            PrincipalAccess = new PrincipalAccess { Principal = principal, AccessMask = AccessRights.ReadAccess | AccessRights.WriteAccess | AccessRights.AppendAccess | AccessRights.AppendToAccess }
                        }
                        : new RevokeAccessRequest { Target = target, Revokee = principal };
                    work.Add((flow, user, req));
                }
            }

            var result = new BulkResult { Total = work.Count };
            for (int start = 0; start < work.Count; start += BatchSize)
            {
                var batch = work.Skip(start).Take(BatchSize).ToList();
                var multi = new ExecuteMultipleRequest
                {
                    Settings = new ExecuteMultipleSettings { ContinueOnError = true, ReturnResponses = false },
                    Requests = new OrganizationRequestCollection()
                };
                multi.Requests.AddRange(batch.Select(b => b.Request));

                ExecuteMultipleResponse resp;
                try
                {
                    resp = (ExecuteMultipleResponse)_service.Execute(multi);
                }
                catch (Exception ex)
                {
                    // the whole batch failed (e.g. connection dropped); record each item so the summary is accurate
                    foreach (var b in batch) result.Failures.Add($"{b.Flow.Value} / {b.User.Name}: {ex.Message}");
                    continue;
                }

                // with ReturnResponses = false only faulted requests come back
                var faulted = new HashSet<int>();
                foreach (var r in resp.Responses)
                {
                    if (r.Fault == null) continue;
                    faulted.Add(r.RequestIndex);
                    var b = batch[r.RequestIndex];
                    result.Failures.Add($"{b.Flow.Value} / {b.User.Name}: {r.Fault.Message}");
                }
                result.Succeeded += batch.Count - faulted.Count;
            }

            var verb = add ? "Added" : "Removed";
            _logInfo($"{verb} {users.Count} Co-Owner(s) across {_flows.Count} flow(s): {result.Succeeded} of {result.Total} succeeded");
            foreach (var f in result.Failures) _logWarn($"Bulk Co-Owner change failed: {f}");
            return result;
        }

        private void ShowSummary(bool add, BulkResult result)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"{(add ? "Added" : "Removed")} {result.Succeeded} of {result.Total} Co-Owner assignment{(result.Total == 1 ? "" : "s")}.");
            if (result.Failures.Any())
            {
                const int maxShown = 10;
                sb.AppendLine();
                sb.AppendLine($"{result.Failures.Count} failed:");
                foreach (var f in result.Failures.Take(maxShown)) sb.AppendLine("• " + f);
                if (result.Failures.Count > maxShown) sb.AppendLine($"...and {result.Failures.Count - maxShown} more. See the XrmToolBox log for the full list.");
            }
            MessageBox.Show(this, sb.ToString(), "Manage Co-Owners", MessageBoxButtons.OK,
                result.Failures.Any() ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        private sealed class BulkResult
        {
            public int Total { get; set; }
            public int Succeeded { get; set; }
            public List<string> Failures { get; } = new List<string>();
        }

        private class ListItem { public Guid Id { get; set; } public string Name { get; set; } public override string ToString() => Name; }
    }
}
