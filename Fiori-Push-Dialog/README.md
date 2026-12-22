# Fiori Push Dialog

Ask the Fiori user a question from inside ABAP, the way a SAP GUI popup does, and continue with the answer:

```abap
IF zcl_pd_dialog=>confirm( iv_message = `Price is below cost. Continue?` ) <> 1.
  RETURN.
ENDIF.
```

Background: [blog post on zonbas.com](https://zonbas.com/fiori-push-dialog-abap/).

The OData request stays open while the user answers. The question is pushed to the browser over **ABAP Push Channels (APC)**. The request waits on an **ABAP Messaging Channel (AMC)** and continues as soon as the answer arrives.

## How it works

![Sequence diagram of a question](docs/flow.png)

1. The UI5 app gives each browser tab a random id. It sends the id with every OData call (`X-Tab-Id` header) and when it opens the WebSocket (`?tab=`).
2. `zcl_pd_dialog` stores the question in `ZPD_QUESTION` and pushes it to that tab only.
3. The tab replies `ACK`. If no ACK arrives within 15 s, the call ends with "no receiver" instead of waiting.
4. The user answers. The answer goes back over the WebSocket. If the WebSocket is not available, the `SubmitAnswer` OData call is used instead.
5. `zcl_pd_answer` stores the answer and signals the AMC channel. The waiting request wakes up and returns the answer.

## Objects

| Object | Purpose |
|---|---|
| `ZPD_QUESTION` (table) | One row per question: status, answer, password hash |
| `ZCL_PD_DIALOG` | API: `confirm`, `ask_values`, `select`, `ask_password` |
| `ZCX_PD_DIALOG` | Cancelled, timed out, no receiver, send failed |
| `ZCL_PD_PUSH` | Sends questions to the tab (or all tabs of the user) |
| `ZCL_PD_ANSWER_WAITER` | Waits on AMC `/answer` (`WAIT FOR MESSAGING CHANNELS`) |
| `ZCL_PD_ANSWER` | Checks and stores an answer, wakes up the waiter |
| `ZCL_PD_CONTEXT` | Reads the tab id of the current OData request |
| `ZCL_APC_WSP_EXT_PD` | APC handler: binds channels, receives ACK / ANSWER / CANCEL |
| `ZCL_PD_EXAMPLE_DPC_EXT` | What your DPC_EXT needs, plus a usage sample |
| `ZPD_CLEANUP` (report) | Deletes old questions; schedule daily |
| `ui5/PushDialog.js` | Browser side: socket, dialogs, ACK, answers |

## Setup

1. **Table** `ZPD_QUESTION` from `abap/zpd_question.tabl.ddl`.
2. **Message class** `ZPD`:

   | No | Text |
   |---|---|
   | 001 | Question not found |
   | 002 | The question is no longer waiting for an answer |
   | 003 | Wrong password |
   | 004 | No screen received the question. Refresh the page and try again |
   | 005 | Cancelled by the user |
   | 006 | No answer within &1 seconds |
   | 007 | The question could not be sent: &1 |
   | 008 | Invalid answer |

3. **AMC** (SAMC) application `ZPD_AMC`, both channels with scope *Client*:
   - `/question`: message type PCP. Send: `ZCL_PD_PUSH`. Receive via APC WebSocket: `ZCL_APC_WSP_EXT_PD`.
   - `/answer`: message type TEXT. Send and receive via session: `ZCL_PD_ANSWER_WAITER`.
4. **APC** (SAPC) application `ZPD_APC`: stateless, PCP protocol, handler `ZCL_APC_WSP_EXT_PD`. Activate its SICF node.
5. **The ABAP classes** in this order: `ZCX_PD_DIALOG`, `ZCL_PD_CONTEXT`, `ZCL_PD_PUSH`, `ZCL_PD_ANSWER_WAITER`, `ZCL_PD_DIALOG`, `ZCL_PD_ANSWER`, `ZCL_APC_WSP_EXT_PD`. They refer to each other, so activate them together.
6. **OData service** (SEGW):
   - Add a function import `SubmitAnswer` (POST) with the string parameters `QuestionId`, `Status`, `Answer` and `Password`, returning `Type`, `Code` and `Message`.
   - Add the constructor and the `execute_action` branch from `ZCL_PD_EXAMPLE_DPC_EXT` to your DPC_EXT.
7. **UI5**: copy `ui5/PushDialog.js` into your app and start it once:

   ```js
   // Component.js
   sap.ui.define(["sap/ui/core/UIComponent", "my/app/util/PushDialog"], function (UIComponent, PushDialog) {
   	return UIComponent.extend("my.app.Component", {
   		init: function () {
   			UIComponent.prototype.init.apply(this, arguments);
   			this._oPushDialog = new PushDialog({ model: this.getModel() });
   			this._oPushDialog.connect();
   		}
   	});
   });
   ```

## Good to know

- **Server resources:** a waiting request holds a work process and keeps any locks it has taken. Use short timeouts (the default is 300 s) and ask before you lock, where you can.
- **Implicit commit:** waiting makes an implicit database commit, as `WAIT UP TO` does. Do not ask questions halfway through database changes that you might still roll back.
- **Calls outside OData:** questions sent from outside an OData request (a report, for example) go to all tabs of the user. These questions do not wait for an ACK.
- **Answer security:** only the user who was asked can answer a question. A second answer or a late answer is rejected.
- **Passwords:** for `ask_password` only a SHA-256 hash of the expected password is stored.
- **When not to use it:** for new RAP / clean-core development, a confirmation step in the UI or a RAP action is usually the better design. This mechanism fits existing SEGW apps with many decisions buried in ABAP.

Requires SAP NetWeaver 7.50 or later (AMC, APC, `WAIT FOR MESSAGING CHANNELS`) and UI5 1.84 or later.
