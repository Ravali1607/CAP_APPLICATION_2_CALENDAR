/* global QUnit */
QUnit.config.autostart = false;

sap.ui.getCore().attachInit(function () {
	"use strict";

	sap.ui.require([
		"application2calendar/test/unit/AllTests"
	], function () {
		QUnit.start();
	});
});
