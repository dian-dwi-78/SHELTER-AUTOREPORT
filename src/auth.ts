import NextAuth from 'next-auth';
import Google from 'next-auth/providers/google';

type ExtendedToken = {
  accessToken?: string;
  refreshToken?: string;
  expiresAt?: number;
  error?: 'RefreshTokenError';
  [key: string]: unknown;
};

type ExtendedSession = {
  accessToken?: string;
  error?: 'RefreshTokenError';
};

async function refreshGoogleAccessToken(token: ExtendedToken): Promise<ExtendedToken> {
  try {
    if (!token.refreshToken) {
      throw new Error('Missing refresh_token');
    }

    const res = await fetch('https://oauth2.googleapis.com/token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: process.env.GOOGLE_CLIENT_ID ?? '',
        client_secret: process.env.GOOGLE_CLIENT_SECRET ?? '',
        grant_type: 'refresh_token',
        refresh_token: token.refreshToken,
      }),
    });

    const data = await res.json();
    if (!res.ok) {
      throw new Error(data.error_description || data.error || 'Failed to refresh token');
    }

    return {
      ...token,
      accessToken: data.access_token as string,
      // expires_in dari Google dalam detik -> ubah ke milidetik
      expiresAt: Date.now() + Number(data.expires_in ?? 3600) * 1000,
      // Pertahankan refresh_token lama jika Google tidak mengirim yang baru
      refreshToken: (data.refresh_token as string | undefined) ?? token.refreshToken,
      error: undefined,
    };
  } catch (err) {
    console.error('[Auth] Gagal refresh Google access_token:', err);
    return {
      ...token,
      error: 'RefreshTokenError',
    };
  }
}

export const { handlers, auth, signIn, signOut } = NextAuth({
  providers: [
    Google({
      clientId: process.env.GOOGLE_CLIENT_ID,
      clientSecret: process.env.GOOGLE_CLIENT_SECRET,
      authorization: {
        params: {
          scope: 'openid email profile https://www.googleapis.com/auth/gmail.send',
          access_type: 'offline',
          prompt: 'consent',
        },
      },
    }),
  ],
  callbacks: {
    async jwt({ token, account }) {
      const extToken = token as ExtendedToken;

      // 1. Login pertama kali: simpan access_token, refresh_token, dan waktu kedaluwarsa
      if (account) {
        return {
          ...extToken,
          accessToken: account.access_token,
          refreshToken: account.refresh_token ?? extToken.refreshToken,
          // account.expires_at dari NextAuth dalam detik (Unix timestamp)
          expiresAt: account.expires_at
            ? account.expires_at * 1000
            : Date.now() + 3600 * 1000,
          error: undefined,
        };
      }

      // 2. Token masih valid (buffer 60 detik sebelum habis): langsung pakai
      if (extToken.expiresAt && Date.now() < extToken.expiresAt - 60_000) {
        return extToken;
      }

      // 3. Token sudah kedaluwarsa: tukar refresh_token secara otomatis
      return refreshGoogleAccessToken(extToken);
    },

    async session({ session, token }) {
      const extToken = token as ExtendedToken;
      const extSession = session as unknown as ExtendedSession;
      extSession.accessToken = extToken.accessToken;
      extSession.error = extToken.error;
      return session;
    },
  },
});