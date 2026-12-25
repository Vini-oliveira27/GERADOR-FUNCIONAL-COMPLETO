const APPLICATION_NAME = "com.digitalsign.eidmiddleware";

const getStatus = () => {
	chrome.runtime.sendNativeMessage(APPLICATION_NAME, { command: "getVersion" }, (message) => {
		console.log(message);
		const status1Span = document.getElementById("status1");
		if (message?.errorCode === 0) {
			status1Span.innerText = "installed";
			status1Span.style.color = "green";
		} else {
			status1Span.innerText = "not installed";
			status1Span.style.color = "red";
		}
		setTimeout(getStatus, 1000);
	});
};

getStatus();
