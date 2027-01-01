// Stands in for the built data model in tests: each call goes to the same code running on the test server.
const send = (text) => { const x = new XMLHttpRequest(); x.open('POST', '/model-rpc', false); x.send(text); return x.responseText; };
export const call = (text) => send(text), open = () => '{"error":"The stand-in can\'t open Excel\'s model."}';
export default async function start() { /* nothing to load */ }
