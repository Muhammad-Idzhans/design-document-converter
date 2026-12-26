import { randomUUID } from "node:crypto";
import NextAuth from "next-auth";
import AzureADProvider from "next-auth/providers/azure-ad";

const clientId = process.env.ENFRASYS_APPLICATION_CLIENT_ID;
const clientSecret = process.env.ENFRASYS_CLIENT_SECRET_VALUE;
const tenantId = process.env.ENFRASYS_DIRECTORY_TENANT_ID;

/**
 * True only for an account of the Enfrasys directory itself. A guest signs in to the same directory, but Microsoft names the
 * guest's own identity provider in "idp"; for a member the claim is absent or names this directory.
 */
function isMember(profile: object): boolean {
  const claim = (name: string): unknown => Reflect.get(profile, name);
  const tid = claim("tid"), idp = claim("idp"), acct = claim("acct");
  if (typeof tid !== "string" || !tid || (acct !== undefined && Number(acct) !== 0)) return false;
  return idp === undefined || (typeof idp === "string" && (idp === claim("iss") || idp === `https://sts.windows.net/${tid}/`));
}

const providers = [];
// Without a tenant, Microsoft would accept accounts of any organization, and signing in is what opens the shared History.
if (clientId && clientSecret && tenantId) {
  providers.push(
    AzureADProvider({
      clientId,
      clientSecret,
      tenantId,
      authorization: {
        params: {
          scope: "openid profile email https://management.azure.com/user_impersonation",
        },
      },
    })
  );
}

const handler = NextAuth({
  providers,
  session: {
    strategy: "jwt",
  },
  pages: {
    signIn: "/", // Redirect to our custom login page if unauthenticated
  },
  events: {
    async signOut({ token }) {
      if (token && process.env.M365_STAGE_C === "1") {
        const { revokeStageCConnection } = await import("../../m365/entra/stage-c");
        revokeStageCConnection(token);
      }
    },
  },
  callbacks: {
    async jwt({ token, profile, account }) {
      if (profile) {
        token.member = isMember(profile);
        // The user's fixed object id in the directory. It is only compared with LEGACY_DOCUMENT_READERS.
        token.oid = Reflect.get(profile, "oid");
        token.name = profile.name;
        // Azure AD sends email as "preferred_username", not "email"
        const preferredUsername: unknown = Reflect.get(profile, "preferred_username");
        token.email = (typeof preferredUsername === "string" && preferredUsername) || profile.email || token.email;
      }
      if (account) token.accessToken = account.access_token;
      // NextAuth also calls this after decrypting an existing application session.
      // Give pre-Stage-C sessions the same private binding as new sign-ins.
      if (token.sub && account) {
        token.clientConnectionSession = randomUUID();
      } else if (token.sub && process.env.M365_STAGE_C === "1" && token.clientConnectionSession === undefined) {
        // Concurrent refreshes of the same old cookie must produce the same binding.
        token.clientConnectionSession = token.jti ?? randomUUID();
      }
      return token;
    },
    async session({ session, token }) {
      if (session.user) {
        session.user.name = token.name as string;
        session.user.email = token.email as string;
      }
      return { ...session, accessToken: token.accessToken };
    },
  },
});

export { handler as GET, handler as POST };
