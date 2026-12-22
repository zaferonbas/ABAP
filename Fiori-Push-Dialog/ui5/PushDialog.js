/*!
 * Fiori Push Dialog - browser side
 * Opens the APC WebSocket, shows the questions pushed by zcl_pd_dialog and
 * sends the answers back. MIT License, https://github.com/zaferonbas/ABAP
 *
 * Usage (e.g. in Component.js init):
 *   this._oPushDialog = new PushDialog({ model: this.getModel() });
 *   this._oPushDialog.connect();
 */
sap.ui.define([
	"sap/ui/base/Object",
	"sap/ui/core/ws/SapPcpWebSocket",
	"sap/ui/core/ws/ReadyState",
	"sap/ui/core/Item",
	"sap/ui/layout/form/SimpleForm",
	"sap/m/Dialog",
	"sap/m/Button",
	"sap/m/Text",
	"sap/m/Label",
	"sap/m/Input",
	"sap/m/Select",
	"sap/m/MultiComboBox",
	"sap/m/CheckBox",
	"sap/m/DatePicker",
	"sap/m/TimePicker",
	"sap/m/MessageBox",
	"sap/m/library",
	"sap/ui/core/library",
	"sap/base/Log"
], function (BaseObject, SapPcpWebSocket, ReadyState, Item, SimpleForm, Dialog, Button, Text, Label, Input, Select,
	MultiComboBox, CheckBox, DatePicker, TimePicker, MessageBox, MLibrary, CoreLibrary, Log) {
	"use strict";

	const ValueState = CoreLibrary.ValueState;
	const ButtonType = MLibrary.ButtonType;

	// Wait this long for the RESULT of an answer sent over the socket, then use OData
	const RESULT_TIMEOUT = 10000;
	const MAX_RETRY = 10;
	// The question is gone (unknown, answered, timed out): just close the dialog
	const CODES_CLOSE = ["ZPD/001", "ZPD/002"];
	const STATE = { I: ValueState.Information, W: ValueState.Warning, E: ValueState.Error, S: ValueState.Success };

	function createTabId() {
		// Kept in memory only, so a duplicated tab gets its own id
		if (window.crypto && window.crypto.randomUUID) {
			return window.crypto.randomUUID();
		}
		const aBytes = new Uint8Array(16);
		window.crypto.getRandomValues(aBytes);
		aBytes[6] = (aBytes[6] & 0x0f) | 0x40;
		aBytes[8] = (aBytes[8] & 0x3f) | 0x80;
		const sHex = Array.from(aBytes, (i) => ("0" + i.toString(16)).slice(-2)).join("");
		return [sHex.slice(0, 8), sHex.slice(8, 12), sHex.slice(12, 16), sHex.slice(16, 20), sHex.slice(20)].join("-");
	}

	function text(sKey, sFallback) {
		const oBundle = sap.ui.getCore().getLibraryResourceBundle("sap.m");
		return (oBundle && oBundle.getText(sKey)) || sFallback;
	}

	return BaseObject.extend("zpd.PushDialog", {

		/**
		 * @param {object} mSettings
		 * @param {sap.ui.model.odata.v2.ODataModel} mSettings.model OData model of the service with SubmitAnswer
		 * @param {string} [mSettings.url="/sap/bc/apc/sap/zpd_apc"] APC WebSocket path
		 */
		constructor: function (mSettings) {
			BaseObject.call(this);
			this._oModel = mSettings.model;
			this._sUrl = mSettings.url || "/sap/bc/apc/sap/zpd_apc";
			this._sTabId = createTabId();
			this._mDialogs = {};
			this._mPending = {};
			this._aSeen = [];
			this._iRetry = 0;
			// The backend reads this header to push questions to this tab only.
			// Note: setHeaders replaces earlier custom headers; add yours here too.
			this._oModel.setHeaders({ "X-Tab-Id": this._sTabId });
		},

		connect: function () {
			this._oSocket = new SapPcpWebSocket(this._sUrl + "?tab=" + encodeURIComponent(this._sTabId),
				SapPcpWebSocket.SUPPORTED_PROTOCOLS.v10);
			this._oSocket.attachMessage(this._onMessage, this);
			this._oSocket.attachOpen(() => {
				this._iRetry = 0;
			});
			this._oSocket.attachClose(() => {
				if (this._bDestroyed || this._iRetry >= MAX_RETRY) {
					return;
				}
				// Reconnect with growing delay, same tab id
				setTimeout(() => this.connect(), Math.min(500 * Math.pow(2, this._iRetry++), 10000));
			});
		},

		destroy: function () {
			this._bDestroyed = true;
			if (this._oSocket) {
				this._oSocket.close();
			}
			BaseObject.prototype.destroy.apply(this, arguments);
		},

		/* ========== incoming messages ========== */

		_onMessage: function (oEvent) {
			const sKind = oEvent.getParameter("data"),
				m = oEvent.getParameter("pcpFields") || {};

			switch (sKind) {
				case "RESULT":
					this._onResult(m);
					return;
				case "CLOSE":
					// The backend stopped waiting: close the dialog if it is still open
					if (this._mDialogs[m.QuestionId]) {
						this._mDialogs[m.QuestionId].close();
					}
					return;
				case "CONFIRM":
				case "VALUES":
				case "SELECT":
				case "PASSWORD":
					break;
				default:
					return;
			}

			// Show each question once
			if (this._aSeen.includes(m.QuestionId)) {
				return;
			}
			this._aSeen.push(m.QuestionId);
			if (this._aSeen.length > 50) {
				this._aSeen.shift();
			}

			// Tell the backend that a screen shows the question
			this._send("ACK", { QuestionId: m.QuestionId });

			const oPayload = m.Payload ? JSON.parse(m.Payload) : {};
			switch (sKind) {
				case "CONFIRM":
					this._showConfirm(m, oPayload);
					break;
				case "VALUES":
					this._showValues(m, oPayload);
					break;
				case "SELECT":
					this._showSelect(m, oPayload);
					break;
				case "PASSWORD":
					this._showPassword(m);
					break;
			}
		},

		/* ========== dialogs ========== */

		_showConfirm: function (m, oPayload) {
			const aButtons = (oPayload.options || []).map((sOption, i) => new Button({
				text: sOption,
				type: i + 1 === oPayload.emphasized ? ButtonType.Emphasized : ButtonType.Default,
				press: (oEvent) => this._submit(oEvent.getSource().getParent(), m.QuestionId, String(i + 1))
			}));
			this._open(m, [new Text({ text: m.Message })], aButtons, STATE[oPayload.messageType]);
		},

		_showPassword: function (m) {
			const oInput = new Input({ type: "Password", width: "100%", submit: () => fnOk() }),
				fnOk = () => {
					if (!oInput.getValue()) {
						oInput.setValueState(ValueState.Error);
						return;
					}
					this._submit(oDialog, m.QuestionId, "A", "", oInput.getValue()).then((bDone) => {
						if (!bDone) {
							oInput.setValue("");
						}
					});
				},
				oDialog = this._open(m, [new Text({ text: m.Message }), oInput], [
					new Button({ text: text("MSGBOX_OK", "OK"), type: ButtonType.Emphasized, press: fnOk })
				]);
		},

		_showSelect: function (m, oPayload) {
			const aItems = (oPayload.items || []).map((o) => new Item({ key: o.key, text: o.value })),
				oControl = oPayload.multiple ?
					new MultiComboBox({ width: "100%", items: aItems }) :
					new Select({ width: "100%", items: aItems, selectedKey: oPayload.defaultKey, forceSelection: true }),
				oDialog = this._open(m, [new Text({ text: m.Message }), oControl], [
					new Button({
						text: text("MSGBOX_OK", "OK"),
						type: ButtonType.Emphasized,
						press: () => {
							const aKeys = oPayload.multiple ? oControl.getSelectedKeys() : [oControl.getSelectedKey()];
							this._submit(oDialog, m.QuestionId, "A", JSON.stringify(aKeys));
						}
					})
				]);
		},

		_showValues: function (m, aFields) {
			const oForm = new SimpleForm({ editable: true, layout: "ResponsiveGridLayout" }),
				aGetters = [];

			(aFields || []).forEach((oField) => {
				let oControl, fnValue;
				switch (oField.type) {
					case "Boolean":
						oControl = new CheckBox({ selected: oField.defaultValue === "X" });
						fnValue = () => (oControl.getSelected() ? "X" : "");
						break;
					case "Date":
						oControl = new DatePicker({ valueFormat: "yyyyMMdd", value: oField.defaultValue });
						fnValue = () => oControl.getValue();
						break;
					case "Time":
						oControl = new TimePicker({ valueFormat: "HHmmss", value: oField.defaultValue });
						fnValue = () => oControl.getValue();
						break;
					default:
						if (oField.values && oField.values.length) {
							oControl = new Select({
								selectedKey: oField.defaultValue,
								forceSelection: !!oField.required,
								items: oField.values.map((o) => new Item({ key: o.key, text: o.value }))
							});
							fnValue = () => oControl.getSelectedKey();
						} else {
							oControl = new Input({
								type: oField.type === "Number" ? "Number" : "Text",
								value: oField.defaultValue,
								maxLength: oField.maxLength || 0
							});
							fnValue = () => oControl.getValue();
						}
				}
				oForm.addContent(new Label({ text: oField.label, required: !!oField.required }));
				oForm.addContent(oControl);
				aGetters.push({ field: oField, control: oControl, value: fnValue });
			});

			const aContent = m.Message ? [new Text({ text: m.Message }), oForm] : [oForm],
				oDialog = this._open(m, aContent, [
					new Button({
						text: text("MSGBOX_OK", "OK"),
						type: ButtonType.Emphasized,
						press: () => {
							let bValid = true;
							const aValues = aGetters.map((o) => {
								const sValue = o.value();
								if (o.field.required && !sValue && o.control.setValueState) {
									o.control.setValueState(ValueState.Error);
									bValid = false;
								}
								return { key: o.field.key, value: sValue };
							});
							if (bValid) {
								this._submit(oDialog, m.QuestionId, "A", JSON.stringify(aValues));
							}
						}
					})
				]);
		},

		/**
		 * Opens a dialog with a Cancel button; Escape cancels as well
		 */
		_open: function (m, aContent, aButtons, sState) {
			const oDialog = new Dialog({
				title: m.Title || "",
				state: sState || ValueState.None,
				contentWidth: "28rem",
				content: aContent,
				buttons: aButtons.concat(new Button({
					text: text("MSGBOX_CANCEL", "Cancel"),
					press: () => this._submit(oDialog, m.QuestionId, "C")
				})),
				escapeHandler: (oPromise) => {
					oPromise.reject();
					this._submit(oDialog, m.QuestionId, "C");
				},
				afterClose: () => {
					delete this._mDialogs[m.QuestionId];
					oDialog.destroy();
				}
			}).addStyleClass("sapUiContentPadding");
			if (aContent.length > 1) {
				aContent[0].addStyleClass("sapUiSmallMarginBottom");
			}
			this._mDialogs[m.QuestionId] = oDialog;
			oDialog.open();
			return oDialog;
		},

		/* ========== answers ========== */

		/**
		 * Sends the answer and closes the dialog on success.
		 * Resolves with false (dialog stays open) on errors such as a wrong password.
		 */
		_submit: function (oDialog, sQuestionId, sStatus, sAnswer, sPassword) {
			oDialog.setBusy(true);
			return this._answer(sQuestionId, sStatus, sAnswer || "", sPassword || "").then(() => {
				oDialog.close();
				return true;
			}, (oError) => {
				oDialog.setBusy(false);
				if (CODES_CLOSE.includes(oError.code)) {
					oDialog.close();
					return true;
				}
				MessageBox.error(oError.message || "Error");
				return false;
			});
		},

		_answer: function (sQuestionId, sStatus, sAnswer, sPassword) {
			const fnOData = () => this._answerOData(sQuestionId, sStatus, sAnswer, sPassword);
			if (!this._isOpen()) {
				return fnOData();
			}
			return new Promise((fnResolve, fnReject) => {
				this._mPending[sQuestionId] = {
					resolve: fnResolve,
					reject: fnReject,
					timer: setTimeout(() => {
						delete this._mPending[sQuestionId];
						fnOData().then(fnResolve, fnReject);
					}, RESULT_TIMEOUT)
				};
				const bSent = this._send(sStatus === "C" ? "CANCEL" : "ANSWER", {
					QuestionId: sQuestionId,
					Status: sStatus,
					Answer: sAnswer,
					Password: sPassword
				});
				if (!bSent) {
					clearTimeout(this._mPending[sQuestionId].timer);
					delete this._mPending[sQuestionId];
					fnOData().then(fnResolve, fnReject);
				}
			});
		},

		_onResult: function (m) {
			const oPending = this._mPending[m.QuestionId];
			if (!oPending) {
				return;
			}
			clearTimeout(oPending.timer);
			delete this._mPending[m.QuestionId];
			if (m.Type === "E") {
				oPending.reject({ code: m.Code, message: m.Message });
			} else {
				oPending.resolve();
			}
		},

		// Fallback without WebSocket. Note: function import parameters travel in the URL.
		_answerOData: function (sQuestionId, sStatus, sAnswer, sPassword) {
			return new Promise((fnResolve, fnReject) => {
				this._oModel.callFunction("/SubmitAnswer", {
					method: "POST",
					urlParameters: { QuestionId: sQuestionId, Status: sStatus, Answer: sAnswer, Password: sPassword },
					success: (oData) => {
						const oResult = (oData && (oData.SubmitAnswer || oData)) || {};
						if (oResult.Type === "E") {
							fnReject({ code: oResult.Code, message: oResult.Message });
						} else {
							fnResolve();
						}
					},
					error: (oError) => fnReject({ message: oError && oError.message })
				});
			});
		},

		_isOpen: function () {
			return !!this._oSocket && this._oSocket.getReadyState() === ReadyState.OPEN;
		},

		_send: function (sText, mFields) {
			if (!this._isOpen()) {
				return false;
			}
			try {
				this._oSocket.send(sText, mFields);
				return true;
			} catch (oError) {
				Log.error("Push dialog: message could not be sent", oError && oError.message);
				return false;
			}
		}
	});
});
