/* global Excel, Office */

Office.onReady(() => {
  Office.actions.associate("centerAcrossSelection", centerAcrossSelection);
});

async function centerAcrossSelection(event) {
  try {
    await Excel.run(async (context) => {
      const selection = context.workbook.getSelectedRange();
      selection.load(["address", "columnCount", "rowCount", "formulas"]);
      await context.sync();

      if (selection.columnCount < 2) {
        throw new UserFacingError(
          "Select at least two cells across a row before using Center Across."
        );
      }

      const unsafeRows = [];
      selection.formulas.forEach((row, rowIndex) => {
        const populatedAfterFirst = row
          .slice(1)
          .some((value) => value !== "" && value !== null);
        if (populatedAfterFirst) {
          unsafeRows.push(rowIndex + 1);
        }
      });

      if (unsafeRows.length > 0) {
        const rows = unsafeRows.slice(0, 5).join(", ");
        const more = unsafeRows.length > 5 ? ", …" : "";
        throw new UserFacingError(
          `Nothing changed. Selected row(s) ${rows}${more} contain data outside ` +
          "the leftmost cell. Clear or move that data first so it is not hidden."
        );
      }

      selection.format.horizontalAlignment =
        Excel.HorizontalAlignment.centerAcrossSelection;
      await context.sync();
    });
  } catch (error) {
    const message =
      error instanceof UserFacingError
        ? error.message
        : "Excel could not apply Center Across Selection. Check that the sheet " +
          "is not protected and try again.";
    await showMessage(message);
  } finally {
    event.completed();
  }
}

class UserFacingError extends Error {}

function showMessage(message) {
  return new Promise((resolve) => {
    const messageUrl = new URL("./message.html", window.location.href);
    messageUrl.searchParams.set("message", message);
    Office.context.ui.displayDialogAsync(
      messageUrl.toString(),
      { height: 30, width: 35, displayInIframe: true },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          const dialog = result.value;
          dialog.addEventHandler(
            Office.EventType.DialogMessageReceived,
            () => {
              dialog.close();
              resolve();
            }
          );
          dialog.addEventHandler(Office.EventType.DialogEventReceived, resolve);
        } else {
          resolve();
        }
      }
    );
  });
}
