const APPLICATION_NAME = "com.digitalsign.eidmiddleware";

let debug = false;
debug && console.log(new Date().toLocaleTimeString(), "starting");

chrome.runtime.onInstalled.addListener((details) => {
	debug && console.log(new Date().toLocaleTimeString(), " - onInstalled - the reason was: ", details);
	if (details.reason == chrome.runtime.OnInstalledReason.INSTALL) {
		debug && console.log(new Date().toLocaleTimeString(), " - onInstalled - sending ping to eId Middleware to test if it is installed");
		chrome.runtime.sendNativeMessage(APPLICATION_NAME, { command: "ping" }, (message) => {
			debug && console.log(new Date().toLocaleTimeString(), " - onInstalled - response from eId Middleware: ", message);
		});
	}
	debug && console.log(new Date().toLocaleTimeString(), " - onInstalled - leaving");
});

const ports = [];
const urlMappers = {
	"localhost:3000": "https://signandgo.digitalsign.pt",
	"localhost:3001": "https://app.signingdesk.com",
};

chrome.runtime.onMessageExternal.addListener((message, sender, sendResponse) => {
	const pid = Math.floor(Math.random() * 899999 + 100000);
	const realHost = new URL(sender.url).host;
	const fakeHost = urlMappers[realHost] || realHost;
	message["skipLicenseCheck"] = fakeHost.includes("signingdesk.com");
	debug && console.log(new Date().toLocaleTimeString(), " - onMessageExternal - ", pid, " - passing message to eId Middleware: ", message, " from: ", sender);
	if (message?.command === "startDssProcess") {
		const nativePort = chrome.runtime.connectNative(APPLICATION_NAME);
		nativePort.onMessage.addListener((response) => {
			debug && console.log(new Date().toLocaleTimeString(), " - onPersistentMessageExternal - ", pid, " - response from eId Middleware: ", response);
			sendResponse(response);
			debug && console.log(new Date().toLocaleTimeString(), " - onPersistentMessageExternal - ", pid, " - response returned");
			ports.push({ nativePort, port: response.result });
		});
		nativePort.postMessage(message);
	} else if (message?.command === "killDssProcess") {
		if (message.port) {
			const portIndex = ports.findIndex(({ port }) => port === message.port);
			if (portIndex > -1) {
				const port = ports[portIndex];
				port?.nativePort?.disconnect();
				ports.splice(portIndex, 1);
			}
		} else {
			for (const port of ports) {
				port?.nativePort?.disconnect();
			}
			ports.splice(0, ports.length);
		}
		sendResponse();
	} else {
		chrome.runtime.sendNativeMessage(APPLICATION_NAME, message, (response) => {
			debug && console.log(new Date().toLocaleTimeString(), " - onMessageExternal - ", pid, " - response from eId Middleware: ", response);
			sendResponse(response);
			debug && console.log(new Date().toLocaleTimeString(), " - onMessageExternal - ", pid, " - response returned");
		});
	}
	debug && console.log(new Date().toLocaleTimeString(), " - onMessageExternal - ", pid, " - leaving");
	return true;
});
