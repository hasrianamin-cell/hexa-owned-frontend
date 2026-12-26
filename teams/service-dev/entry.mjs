import {graph} from "./graph.mjs";
import {mount} from "./ui.mjs";
const {PublicClientApplication,InteractionRequiredAuthError}=globalThis.msal||{};
const tenant="822395f9-53a5-4241-86bc-b333b2218342",redirect="https://hexahessman-th.com/teams/service-dev/";
const scopes=["https://graph.microsoft.com/Lists.SelectedOperations.Selected"];
const msg=document.querySelector("#message"),badge=document.querySelector("#badge");
async function main(){
if(location.origin+location.pathname!==redirect)throw Error("Incorrect DEV URL - use approved route.");
const auth=new PublicClientApplication({auth:{clientId:"27f3fbd6-1414-42f0-b7c1-50b602ccc47c",authority:"https://login.microsoftonline.com/"+tenant,redirectUri:redirect,navigateToLoginRequestUrl:false},cache:{cacheLocation:"sessionStorage"}});
await auth.initialize();const response=await auth.handleRedirectPromise();let account=response?.account||auth.getActiveAccount();if(!account&&auth.getAllAccounts().length===1)account=auth.getAllAccounts()[0];
const login=document.querySelector("#signin");login.onclick=()=>auth.loginRedirect({scopes,prompt:"select_account"}).catch(()=>{msg.textContent="Sign-in failed.";});
if(!account)return;if(account.tenantId!==tenant)throw Error("Wrong tenant.");auth.setActiveAccount(account);
const api=graph(async()=>{try{const r=await auth.acquireTokenSilent({account,scopes});if(!r.scopes.some(s=>s.toLowerCase().endsWith("lists.selectedoperations.selected")))throw Error("Required scope missing");return r.accessToken;}catch(e){if(e instanceof InteractionRequiredAuthError){await auth.acquireTokenRedirect({account,scopes});}throw e;}});
login.textContent="Sign out";login.onclick=()=>auth.logoutRedirect({account,postLogoutRedirectUri:redirect});
await mount(document,api,account.username);badge.textContent="SharePoint DEV · signed in";
}
main().catch(()=>{msg.textContent="DEV connection blocked. Sign in or verify approved permissions; no mock fallback.";badge.textContent="Blocked";});

