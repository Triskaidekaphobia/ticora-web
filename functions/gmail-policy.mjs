export function gmailAllowed(user, provider) {
  return provider === 'google.com' && user?.emailVerified === true &&
    /^[^@\s]+@gmail\.com$/i.test(user.email || '')
}
