# coding: utf8
from Autodesk.Revit.DB import Transaction, FabricationPart
from Autodesk.Revit.UI import TaskDialog
from Autodesk.Revit.UI.Selection import ObjectType, ISelectionFilter
from Autodesk.Revit.Exceptions import InvalidOperationException
import clr
clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
from System.Windows.Forms import NotifyIcon, ToolTipIcon, Timer
from System.Drawing import SystemIcons

# Get the active document and UI document
uidoc = __revit__.ActiveUIDocument
doc = uidoc.Document

# List to collect messages
messages = []


def get_id_value(element_id):
    """ElementId to integer, compatible with Revit 2022-2027.
    Revit 2024+ uses ElementId.Value (long); 2022-2023 only have IntegerValue."""
    if hasattr(element_id, "Value"):
        return element_id.Value
    return element_id.IntegerValue


def notify(message, title="Disconnect Fabrication Parts", timeout=5000):
    """Native Windows balloon notification, closes on its own (no OK click).
    Falls back to a dialog if the balloon cannot be shown."""
    try:
        icon = NotifyIcon()
        icon.Icon = SystemIcons.Information
        icon.Visible = True
        icon.ShowBalloonTip(timeout, title, message, ToolTipIcon.Info)

        # Remove the tray icon once the balloon is gone
        timer = Timer()
        timer.Interval = timeout + 1000

        def cleanup(sender, args):
            timer.Stop()
            timer.Dispose()
            icon.Visible = False
            icon.Dispose()

        timer.Tick += cleanup
        timer.Start()
    except Exception:
        TaskDialog.Show(title, message)


class FabricationPartSelectionFilter(ISelectionFilter):
    """Allow only Fabrication Parts to be selected"""
    def AllowElement(self, element):
        return isinstance(element, FabricationPart)

    def AllowReference(self, reference, position):
        return False


def get_connector_manager(element):
    """Get connector manager for Fabrication parts"""
    if hasattr(element, 'ConnectorManager') and element.ConnectorManager:
        return element.ConnectorManager
    raise AttributeError("No connector manager found")


def disconnect_all_connectors(el):
    """Disconnect all connectors on an element"""
    try:
        connector_manager = get_connector_manager(el)
    except AttributeError:
        raise AttributeError("No connector manager")

    owner_id = get_id_value(el.Id)

    # Snapshot the connectors so the collection is not modified while iterating
    for connector in list(connector_manager.Connectors):
        if not connector.IsConnected:
            continue

        connected_connectors = []
        for other_connector in connector.AllRefs:
            if get_id_value(other_connector.Owner.Id) != owner_id:
                connected_connectors.append(other_connector)

        for other_connector in connected_connectors:
            try:
                connector.DisconnectFrom(other_connector)
            except Exception as ex:
                messages.append("Failed to disconnect connector: {}".format(str(ex)))


def disconnect():
    """Main function to disconnect selected fabrication parts"""
    global messages
    messages = []
    done_count = 0

    try:
        selection_filter = FabricationPartSelectionFilter()
        selected_refs = uidoc.Selection.PickObjects(
            ObjectType.Element,
            selection_filter,
            "Select fabrication parts to disconnect (press Finish when done)"
        )

        if not selected_refs:
            TaskDialog.Show("Disconnect Fabrication Parts", "No fabrication parts selected")
            return

        transaction = Transaction(doc, "Disconnect fabrication parts")
        transaction.Start()

        try:
            for ref in selected_refs:
                el = doc.GetElement(ref.ElementId)
                try:
                    disconnect_all_connectors(el)
                    done_count += 1
                except Exception as e:
                    messages.append("Error disconnecting element {}: {}".format(
                        get_id_value(el.Id),
                        str(e)
                    ))

            transaction.Commit()

            summary = "Disconnected {} fabrication part(s).".format(done_count)
            if messages:
                # Problems need attention, so they stay in a dialog with the details
                TaskDialog.Show(
                    "Disconnect Complete",
                    summary + "\n\nIssues:\n" + "\n".join(messages)
                )
            else:
                notify(summary)

        except Exception as e:
            transaction.RollBack()
            TaskDialog.Show("Error", "Transaction failed: {}".format(str(e)))

    except InvalidOperationException:
        TaskDialog.Show("Disconnect Fabrication Parts", "Selection cancelled by user")


disconnect()