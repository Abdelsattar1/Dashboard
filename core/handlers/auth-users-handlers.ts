import type { UserProfile, UserRole } from '../../src/types/bi.ts';
import {
  HandlerHttpError,
  getDynamicActiveSectors,
  normalizeHandlerError,
  parseStrictUserRole,
  requireHandlerAdmin,
  requireHandlerUser,
  sanitizeSectorsInput,
  type HandlerContext,
} from './types.ts';

export interface DbUserRowLike {
  id: number;
  username: string;
  full_name: string;
  email: string | null;
  role: string;
  allowed_sectors: string;
  password_hash?: string;
  must_change_password?: number;
  is_active: number;
  created_at: string;
}

const SAFE_USER_SELECT_COLUMNS =
  'id, username, full_name, email, role, allowed_sectors, must_change_password, is_active, created_at';

export function mapUserProfileRow(row: DbUserRowLike): UserProfile {
  let allowedSectors: string[] = [];
  try {
    const parsed = JSON.parse(row.allowed_sectors);
    if (Array.isArray(parsed)) {
      allowedSectors = parsed.map((v) => String(v || '').trim()).filter(Boolean);
    }
  } catch {
    allowedSectors = [];
  }
  const role: UserRole =
    row.role === 'admin'
      ? 'admin'
      : row.role === 'sector_manager'
        ? 'sector_manager'
        : 'standard_user';
  return {
    id: Number(row.id),
    username: row.username,
    fullName: row.full_name,
    email: row.email,
    role,
    allowedSectors,
    mustChangePassword: Boolean(row.must_change_password),
    isActive: row.is_active === 1,
    createdAt: row.created_at,
  };
}

function buildSectorSelectionError(availableSectors: string[]): string {
  return availableSectors.length === 0
    ? 'لا توجد قطاعات متاحة حالياً لتعيينها للمستخدم'
    : 'يرجى تحديد قطاع واحد صالح على الأقل لهذا المستخدم من قائمة القطاعات المعتمدة';
}

function parsePositiveUserId(raw: unknown): number {
  const id = Number(raw);
  if (!Number.isInteger(id) || id <= 0) {
    throw new HandlerHttpError(400, 'معرف المستخدم غير صالح');
  }
  return id;
}

// ==================== AUTH HANDLERS ====================

export function handleGetAuthStatus(
  ctx: HandlerContext,
  opts?: {
    hasEnvPasscode?: boolean;
    clientMode?: boolean;
    supabaseConfigured?: boolean;
    authProvider?: 'supabase' | 'local';
  }
) {
  try {
    if (opts?.supabaseConfigured) {
      return {
        needsSetup: false,
        hasEnvPasscode: false,
        clientMode: Boolean(opts.clientMode),
        supabaseConfigured: true,
        authProvider: 'supabase' as const,
      };
    }

    const adminCountRow = ctx.db
      .prepare(`SELECT COUNT(*) AS cnt FROM users WHERE role = 'admin' AND is_active = 1`)
      .get() as { cnt: number };

    const result: {
      needsSetup: boolean;
      hasEnvPasscode: boolean;
      clientMode?: boolean;
      supabaseConfigured?: boolean;
      authProvider?: 'supabase' | 'local';
    } = {
      needsSetup: adminCountRow.cnt === 0,
      hasEnvPasscode: Boolean(opts?.hasEnvPasscode),
    };

    if (opts?.clientMode !== undefined) result.clientMode = opts.clientMode;
    if (opts?.supabaseConfigured !== undefined) result.supabaseConfigured = opts.supabaseConfigured;
    if (opts?.authProvider !== undefined) result.authProvider = opts.authProvider;

    return result;
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر التحقق من حالة تهيئة النظام');
  }
}

export async function handleSetupAdmin(
  ctx: HandlerContext,
  input: {
    username?: string;
    fullName?: string;
    email?: string;
    password?: string;
  },
  deps: {
    hashPassword: (plain: string) => string | Promise<string>;
    signToken: (profile: UserProfile) => string;
    blockedReason?: string;
  }
): Promise<{ token: string; user: UserProfile }> {
  const cleanUsername = String(input.username || '').trim().toLowerCase();
  const cleanName = String(input.fullName || '').trim();
  const cleanPass = String(input.password || '');

  if (!cleanUsername || cleanUsername.length < 3) {
    throw new HandlerHttpError(400, 'يجب أن يكون اسم المستخدم 3 أحرف على الأقل');
  }
  if (!cleanName) {
    throw new HandlerHttpError(400, 'يرجى إدخال الاسم الكامل');
  }
  if (cleanPass.length < 8) {
    throw new HandlerHttpError(400, 'يجب أن تكون كلمة المرور 8 أحرف على الأقل');
  }

  if (deps.blockedReason) {
    throw new HandlerHttpError(403, deps.blockedReason);
  }

  try {
    const existingAdmin = ctx.db
      .prepare(`SELECT COUNT(*) AS cnt FROM users WHERE role = 'admin'`)
      .get() as { cnt: number };

    if (existingAdmin.cnt > 0) {
      throw new HandlerHttpError(403, 'تم إعداد حساب مدير النظام مسبقًا. يرجى تسجيل الدخول.');
    }

    const now = new Date().toISOString();
    const pwHash = await deps.hashPassword(cleanPass);

    const result = ctx.db
      .prepare(
        `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
         VALUES (?, ?, ?, 'admin', ?, ?, 0, 1, ?)`
      )
      .run(
        cleanUsername,
        cleanName,
        input.email ? String(input.email).trim() : null,
        JSON.stringify(['ALL']),
        pwHash,
        now
      );

    const createdRow = ctx.db
      .prepare(`SELECT ${SAFE_USER_SELECT_COLUMNS} FROM users WHERE id = ?`)
      .get(Number(result.lastInsertRowid)) as DbUserRowLike;

    const user = mapUserProfileRow(createdRow);
    const token = deps.signToken(user);
    return { token, user };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر إعداد حساب مدير النظام');
  }
}

export async function handleLogin(
  ctx: HandlerContext,
  input: {
    username?: string;
    email?: string;
    password?: string;
  },
  deps: {
    verifyPassword: (plain: string, storedHash: string) => boolean | Promise<boolean>;
    signToken: (profile: UserProfile) => string;
    verifyEnvPasscode?: (plain: string) => boolean;
    supabaseSignIn?: (identifier: string, password: string) => Promise<{ token: string; user: UserProfile }>;
    missingCredentialsMessage?: string;
  }
): Promise<{ token: string; user: UserProfile }> {
  const cleanIdentifier = String(input.email || input.username || '').trim().toLowerCase();
  const cleanPass = String(input.password || '');

  if (!cleanIdentifier || !cleanPass) {
    throw new HandlerHttpError(
      400,
      deps.missingCredentialsMessage ||
        (deps.supabaseSignIn
          ? 'يرجى إدخال البريد الإلكتروني وكلمة المرور'
          : 'يرجى إدخال اسم المستخدم وكلمة المرور')
    );
  }

  if (deps.supabaseSignIn) {
    try {
      return await deps.supabaseSignIn(cleanIdentifier, cleanPass);
    } catch (err) {
      if (err instanceof HandlerHttpError) throw err;
      throw new HandlerHttpError(401, 'بيانات الدخول غير صحيحة أو تعذر التحقق من الحساب');
    }
  }

  try {
    const row = ctx.db
      .prepare('SELECT * FROM users WHERE lower(username) = ?')
      .get(cleanIdentifier) as DbUserRowLike | undefined;

    if (!row || row.is_active !== 1) {
      throw new HandlerHttpError(401, 'بيانات الدخول غير صحيحة أو الحساب غير مفعل');
    }

    const envMatches = Boolean(
      row.role === 'admin' && deps.verifyEnvPasscode && deps.verifyEnvPasscode(cleanPass)
    );
    const hashMatches = await deps.verifyPassword(cleanPass, String(row.password_hash || ''));

    if (!envMatches && !hashMatches) {
      throw new HandlerHttpError(401, 'بيانات الدخول غير صحيحة');
    }

    const user = mapUserProfileRow(row);
    const token = deps.signToken(user);
    return { token, user };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تسجيل الدخول');
  }
}

export function handleGetAuthMe(ctx: HandlerContext): { user: UserProfile } {
  const user = requireHandlerUser(ctx.user);
  return { user };
}

export async function handleChangeOwnPassword(
  ctx: HandlerContext,
  input: { currentPassword?: string; newPassword?: string },
  deps: {
    hashPassword: (plain: string) => string | Promise<string>;
    verifyPassword: (plain: string, storedHash: string) => boolean | Promise<boolean>;
    supabaseChangePassword?: (newPassword: string, currentPassword: string) => Promise<void>;
  }
): Promise<{ success: true; user: UserProfile }> {
  const u = requireHandlerUser(ctx.user);
  const newPass = String(input.newPassword || '');
  const currentPass = String(input.currentPassword || '');

  if (newPass.length < 8) {
    throw new HandlerHttpError(400, 'كلمة المرور الجديدة يجب أن لا تقل عن 8 أحرف');
  }

  if (deps.supabaseChangePassword) {
    try {
      await deps.supabaseChangePassword(newPass, currentPass);
      return { success: true, user: u };
    } catch (err) {
      throw normalizeHandlerError(err, 'تعذر تحديث كلمة المرور');
    }
  }

  try {
    const row = ctx.db.prepare('SELECT * FROM users WHERE id = ?').get(u.id) as DbUserRowLike | undefined;
    if (!row || !(await deps.verifyPassword(currentPass, String(row.password_hash || '')))) {
      throw new HandlerHttpError(400, 'كلمة المرور الحالية غير صحيحة');
    }
    if (row.must_change_password === 1 && currentPass === newPass) {
      throw new HandlerHttpError(400, 'كلمة المرور الجديدة يجب أن تختلف عن كلمة المرور المبدئية');
    }

    const nextHash = await deps.hashPassword(newPass);
    ctx.db
      .prepare('UPDATE users SET password_hash = ?, must_change_password = 0 WHERE id = ?')
      .run(nextHash, u.id);

    const updated = ctx.db
      .prepare(`SELECT ${SAFE_USER_SELECT_COLUMNS} FROM users WHERE id = ?`)
      .get(u.id) as DbUserRowLike;

    return { success: true, user: mapUserProfileRow(updated) };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تغيير كلمة المرور');
  }
}

// ==================== USER MANAGEMENT HANDLERS (ADMIN ONLY) ====================

export function handleListUsers(
  ctx: HandlerContext,
  opts?: { remoteUsers?: UserProfile[]; remoteAvailableSectors?: string[] }
): { users: UserProfile[]; availableSectors: string[] } {
  requireHandlerAdmin(ctx.user);

  if (opts && 'remoteUsers' in opts) {
    if (!Array.isArray(opts.remoteUsers) || !Array.isArray(opts.remoteAvailableSectors)) {
      throw new HandlerHttpError(500, 'تعذر تحميل المستخدمين أو قائمة القطاعات');
    }
    return {
      users: opts.remoteUsers,
      availableSectors: opts.remoteAvailableSectors,
    };
  }

  const availableSectors = getDynamicActiveSectors(ctx.db);
  try {
    const rows = ctx.db
      .prepare(`SELECT ${SAFE_USER_SELECT_COLUMNS} FROM users ORDER BY id ASC`)
      .all() as DbUserRowLike[];
    return {
      users: rows.map(mapUserProfileRow),
      availableSectors,
    };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحميل المستخدمين والقطاعات');
  }
}

export async function handleCreateUser(
  ctx: HandlerContext,
  input: {
    username?: string;
    fullName?: string;
    email?: string | null;
    role?: string;
    allowedSectors?: string[];
    password?: string;
    mustChangePassword?: boolean;
  },
  deps: {
    hashPassword: (plain: string) => string | Promise<string>;
    disabledReason?: string;
  }
): Promise<{ user: UserProfile }> {
  requireHandlerAdmin(ctx.user);

  const cleanUsername = String(input.username || '').trim().toLowerCase();
  const cleanName = String(input.fullName || '').trim();
  const cleanPass = String(input.password || '');
  const cleanRole = parseStrictUserRole(input.role ?? 'standard_user');
  const forceFirstChange = typeof input.mustChangePassword === 'boolean' ? input.mustChangePassword : true;

  if (!cleanRole) {
    throw new HandlerHttpError(400, 'الدور الوظيفي المحدد غير صالح');
  }
  if (!cleanUsername || cleanUsername.length < 3) {
    throw new HandlerHttpError(400, 'اسم المستخدم يجب أن يكون 3 أحرف على الأقل');
  }
  if (!cleanName) {
    throw new HandlerHttpError(400, 'يرجى إدخال الاسم الكامل');
  }
  if (cleanPass.length < 8) {
    throw new HandlerHttpError(400, 'كلمة المرور المبدئية يجب أن لا تقل عن 8 أحرف');
  }

  const availableSectors = getDynamicActiveSectors(ctx.db);
  const sectors =
    cleanRole === 'admin'
      ? ['ALL']
      : sanitizeSectorsInput(input.allowedSectors, availableSectors, { allowAllMarker: false });

  if (cleanRole !== 'admin' && sectors.length === 0) {
    throw new HandlerHttpError(400, buildSectorSelectionError(availableSectors));
  }

  if (deps.disabledReason) {
    throw new HandlerHttpError(403, deps.disabledReason);
  }

  try {
    const exists = ctx.db.prepare('SELECT id FROM users WHERE lower(username) = ?').get(cleanUsername);
    if (exists) {
      throw new HandlerHttpError(409, 'اسم المستخدم مسجل بالفعل');
    }

    const now = new Date().toISOString();
    const pwHash = await deps.hashPassword(cleanPass);

    const resInsert = ctx.db
      .prepare(
        `INSERT INTO users (username, full_name, email, role, allowed_sectors, password_hash, must_change_password, is_active, created_at)
         VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?)`
      )
      .run(
        cleanUsername,
        cleanName,
        input.email ? String(input.email).trim() : null,
        cleanRole,
        JSON.stringify(sectors),
        pwHash,
        forceFirstChange ? 1 : 0,
        now
      );

    const created = ctx.db
      .prepare(`SELECT ${SAFE_USER_SELECT_COLUMNS} FROM users WHERE id = ?`)
      .get(Number(resInsert.lastInsertRowid)) as DbUserRowLike;

    return { user: mapUserProfileRow(created) };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر إنشاء المستخدم الجديد', { treatConflictAs409: true });
  }
}

export async function handleResetUserPassword(
  ctx: HandlerContext,
  input: { targetId: number; temporaryPassword?: string },
  deps: {
    hashPassword: (plain: string) => string | Promise<string>;
    disabledReason?: string;
  }
): Promise<{ user: UserProfile }> {
  requireHandlerAdmin(ctx.user);
  const targetId = parsePositiveUserId(input.targetId);
  const cleanPass = String(input.temporaryPassword || '');

  if (cleanPass.length < 8) {
    throw new HandlerHttpError(400, 'كلمة المرور المبدئية يجب أن لا تقل عن 8 أحرف');
  }

  try {
    const existing = ctx.db
      .prepare(`SELECT ${SAFE_USER_SELECT_COLUMNS} FROM users WHERE id = ?`)
      .get(targetId) as DbUserRowLike | undefined;
    if (!existing) {
      throw new HandlerHttpError(404, 'المستخدم غير موجود');
    }

    if (deps.disabledReason) {
      throw new HandlerHttpError(403, deps.disabledReason);
    }

    const nextHash = await deps.hashPassword(cleanPass);
    ctx.db
      .prepare('UPDATE users SET password_hash = ?, must_change_password = 1 WHERE id = ?')
      .run(nextHash, targetId);

    const updated = ctx.db
      .prepare(`SELECT ${SAFE_USER_SELECT_COLUMNS} FROM users WHERE id = ?`)
      .get(targetId) as DbUserRowLike;

    return { user: mapUserProfileRow(updated) };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر إعادة تعيين كلمة المرور', { treatNotFoundAs404: true });
  }
}

export interface UpdateUserInput {
  targetId: number;
  fullName?: string;
  email?: string | null;
  role?: string;
  allowedSectors?: string[];
  isActive?: boolean;
  newPassword?: string;
  mustChangePassword?: boolean;
}

export async function handleUpdateUser(
  ctx: HandlerContext,
  input: UpdateUserInput,
  deps: {
    hashPassword: (plain: string) => string | Promise<string>;
    disabledReason?: string;
  }
): Promise<{ user: UserProfile }> {
  const admin = requireHandlerAdmin(ctx.user);
  const targetId = parsePositiveUserId(input.targetId);

  try {
    const existing = ctx.db.prepare('SELECT * FROM users WHERE id = ?').get(targetId) as DbUserRowLike | undefined;
    if (!existing) {
      throw new HandlerHttpError(404, 'المستخدم غير موجود');
    }

    let nextRole: UserRole =
      existing.role === 'admin'
        ? 'admin'
        : existing.role === 'sector_manager'
          ? 'sector_manager'
          : 'standard_user';

    if (input.role !== undefined) {
      const parsed = parseStrictUserRole(input.role);
      if (!parsed) {
        throw new HandlerHttpError(400, 'الدور الوظيفي المحدد غير صالح');
      }
      nextRole = parsed;
    }

    const nextActive = typeof input.isActive === 'boolean' ? (input.isActive ? 1 : 0) : existing.is_active;

    if (targetId === admin.id && (nextRole !== 'admin' || nextActive === 0)) {
      throw new HandlerHttpError(400, 'لا يمكنك تعطيل حسابك أو خفض صلاحيتك أثناء تسجيل الدخول');
    }

    const availableSectors = getDynamicActiveSectors(ctx.db);
    let nextSectorsList: string[] = [];

    if (nextRole === 'admin') {
      nextSectorsList = ['ALL'];
    } else if (input.allowedSectors !== undefined) {
      const cleaned = sanitizeSectorsInput(input.allowedSectors, availableSectors, { allowAllMarker: false });
      if (cleaned.length === 0) {
        throw new HandlerHttpError(400, buildSectorSelectionError(availableSectors));
      }
      nextSectorsList = cleaned;
    } else {
      let existingList: string[] = [];
      try {
        const parsed = JSON.parse(existing.allowed_sectors);
        if (Array.isArray(parsed)) {
          existingList = sanitizeSectorsInput(parsed, availableSectors, { allowAllMarker: false });
        }
      } catch {
        existingList = [];
      }
      if (existingList.length === 0) {
        throw new HandlerHttpError(400, buildSectorSelectionError(availableSectors));
      }
      nextSectorsList = existingList;
    }

    if (input.newPassword && input.newPassword.length > 0 && input.newPassword.length < 8) {
      throw new HandlerHttpError(400, 'كلمة المرور الجديدة يجب أن تكون 8 أحرف على الأقل');
    }

    if (deps.disabledReason) {
      throw new HandlerHttpError(403, deps.disabledReason);
    }

    const hasNewPass = Boolean(input.newPassword && input.newPassword.length >= 8);
    const nextHash = hasNewPass ? await deps.hashPassword(input.newPassword!) : String(existing.password_hash || '');
    const nextMustChange =
      typeof input.mustChangePassword === 'boolean'
        ? input.mustChangePassword
          ? 1
          : 0
        : hasNewPass
          ? 0
          : existing.must_change_password ?? 0;

    ctx.db
      .prepare(
        `UPDATE users
         SET full_name = ?, email = ?, role = ?, allowed_sectors = ?, is_active = ?, password_hash = ?, must_change_password = ?
         WHERE id = ?`
      )
      .run(
        input.fullName ? String(input.fullName).trim() : existing.full_name,
        input.email !== undefined ? (input.email ? String(input.email).trim() : null) : existing.email,
        nextRole,
        JSON.stringify(nextSectorsList),
        nextActive,
        nextHash,
        nextMustChange,
        targetId
      );

    const updated = ctx.db
      .prepare(`SELECT ${SAFE_USER_SELECT_COLUMNS} FROM users WHERE id = ?`)
      .get(targetId) as DbUserRowLike;

    return { user: mapUserProfileRow(updated) };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحديث بيانات المستخدم', { treatNotFoundAs404: true });
  }
}

export async function handleUpdateSupabaseUser(
  ctx: HandlerContext,
  input: Omit<UpdateUserInput, 'newPassword' | 'mustChangePassword' | 'email'>,
  deps: {
    listProfiles: () => Promise<UserProfile[]>;
    listAvailableSectors: () => Promise<string[]>;
    updateProfile: (
      authUid: string,
      patch: {
        fullName?: string;
        role: UserRole;
        allowedSectors: string[];
        isActive: boolean;
      }
    ) => Promise<UserProfile>;
  }
): Promise<{ user: UserProfile }> {
  const admin = requireHandlerAdmin(ctx.user);
  const targetId = parsePositiveUserId(input.targetId);

  try {
    const profiles = await deps.listProfiles();
    const targetProfile = profiles.find((p) => p.id === targetId);
    if (!targetProfile || !targetProfile.authUid) {
      throw new HandlerHttpError(404, 'ملف المستخدم غير موجود');
    }

    let nextRole: UserRole = targetProfile.role;
    if (input.role !== undefined) {
      const parsed = parseStrictUserRole(input.role);
      if (!parsed) {
        throw new HandlerHttpError(400, 'الدور الوظيفي المحدد غير صالح');
      }
      nextRole = parsed;
    }

    const nextActive = typeof input.isActive === 'boolean' ? input.isActive : targetProfile.isActive;
    if (targetId === admin.id && (nextRole !== 'admin' || !nextActive)) {
      throw new HandlerHttpError(400, 'لا يمكنك تعطيل حسابك أو خفض صلاحيتك أثناء تسجيل الدخول');
    }

    let nextSectorsList = targetProfile.allowedSectors;
    if (nextRole === 'admin') {
      nextSectorsList = ['ALL'];
    } else if (input.allowedSectors !== undefined) {
      const availableSectors = await deps.listAvailableSectors();
      const cleaned = sanitizeSectorsInput(input.allowedSectors, availableSectors, { allowAllMarker: false });
      if (Array.isArray(input.allowedSectors) && input.allowedSectors.length > 0 && cleaned.length === 0) {
        throw new HandlerHttpError(
          400,
          availableSectors.length === 0
            ? 'لا توجد قطاعات متاحة حالياً لتعيينها للمستخدم'
            : 'القطاعات المحددة غير موجودة في قائمة القطاعات المعتمدة'
        );
      }
      nextSectorsList = cleaned;
    }

    const updated = await deps.updateProfile(targetProfile.authUid, {
      fullName: input.fullName ? String(input.fullName).trim() : undefined,
      role: nextRole,
      allowedSectors: nextSectorsList,
      isActive: nextActive,
    });
    return { user: updated };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر تحديث ملف المستخدم السحابي', { treatNotFoundAs404: true });
  }
}

export function handleDeleteUser(
  ctx: HandlerContext,
  input: { targetId: number },
  opts?: { disabledReason?: string }
): { success: true } {
  const admin = requireHandlerAdmin(ctx.user);
  const targetId = parsePositiveUserId(input.targetId);

  if (targetId === admin.id) {
    throw new HandlerHttpError(400, 'لا يمكنك حذف حسابك النشط');
  }
  if (opts?.disabledReason) {
    throw new HandlerHttpError(403, opts.disabledReason);
  }

  try {
    const existing = ctx.db.prepare('SELECT id FROM users WHERE id = ?').get(targetId);
    if (!existing) {
      throw new HandlerHttpError(404, 'المستخدم غير موجود');
    }
    ctx.db.prepare('DELETE FROM users WHERE id = ?').run(targetId);
    return { success: true };
  } catch (err) {
    throw normalizeHandlerError(err, 'تعذر حذف المستخدم', { treatNotFoundAs404: true });
  }
}
