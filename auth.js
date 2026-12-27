import {initializeApp} from 'firebase/app'
import {getAuth,signInWithPopup,GoogleAuthProvider,onAuthStateChanged,signOut} from 'firebase/auth'
import {gmailAllowed} from './functions/gmail-policy.mjs'
const $=id=>document.getElementById(id)
const configured=CONFIG.apiKey&&CONFIG.authDomain&&CONFIG.projectId&&CONFIG.appId&&CONFIG.gmailPolicyActive===true&&location.protocol!=='file:'
const message=text=>{$('authMessage').textContent=text;$('authMessage').hidden=!text}
if(configured){
 const {gmailPolicyActive,...webConfig}=CONFIG
 const auth=getAuth(initializeApp(webConfig))
 const provider=new GoogleAuthProvider()
 provider.setCustomParameters({prompt:'select_account'})
 let pending=false
 onAuthStateChanged(auth,async user=>{
   $('buttons').hidden=true
   if(user){
     try{
       const token=await user.getIdTokenResult()
       if(auth.currentUser!==user)return
       if(!gmailAllowed(user,token.signInProvider)){
         message('Solo se admiten cuentas verificadas de Gmail.')
         await signOut(auth)
         return
       }
     }catch{message('No pudimos verificar tu cuenta.');await signOut(auth);return}
   }
   $('google').hidden=!!user
   $('account').textContent=user?.email||''
   $('exit').hidden=!user
   $('buttons').hidden=false
 })
 $('google').onclick=async()=>{
   if(pending)return
   pending=true;message('');$('google').disabled=true
   try{await signInWithPopup(auth,provider)}
   catch(error){
     const messages={'auth/popup-blocked':'Permite ventanas emergentes para acceder con Google.','auth/unauthorized-domain':'Este dominio aún no está autorizado.','auth/popup-closed-by-user':'','auth/network-request-failed':'Revisa tu conexión e inténtalo de nuevo.'}
     message(messages[error.code]??'No pudimos iniciar sesión. Usa una dirección verificada @gmail.com.')
   }finally{pending=false;$('google').disabled=false}
 }
 $('exit').onclick=()=>signOut(auth).catch(()=>message('No se pudo cerrar la sesión. Inténtalo otra vez.'))
}
if(!configured && location.protocol==='file:'){
 $('buttons').hidden=false
 $('google').onclick=()=>$('previewLogin').showModal()
}
