using System;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql.EntityFrameworkCore.PostgreSQL.Metadata;

#nullable disable

namespace M365Orchestrator.Infrastructure.Migrations
{
    /// <inheritdoc />
    public partial class IdentityAuthentication : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.Sql("""
                ALTER TABLE local_admins DROP CONSTRAINT IF EXISTS local_admins_email_key;
                DROP INDEX IF EXISTS "IX_local_admins_email";
                """);

            migrationBuilder.AlterColumn<string>(
                name: "password_hash",
                table: "local_admins",
                type: "text",
                nullable: true,
                oldClrType: typeof(string),
                oldType: "text");

            migrationBuilder.AlterColumn<string>(
                name: "email",
                table: "local_admins",
                type: "character varying(256)",
                maxLength: 256,
                nullable: true,
                oldClrType: typeof(string),
                oldType: "text");

            migrationBuilder.AddColumn<int>(
                name: "access_failed_count",
                table: "local_admins",
                type: "integer",
                nullable: false,
                defaultValue: 0);

            migrationBuilder.AddColumn<string>(
                name: "concurrency_stamp",
                table: "local_admins",
                type: "text",
                nullable: true);

            migrationBuilder.AddColumn<bool>(
                name: "email_confirmed",
                table: "local_admins",
                type: "boolean",
                nullable: false,
                defaultValue: false);

            migrationBuilder.AddColumn<bool>(
                name: "lockout_enabled",
                table: "local_admins",
                type: "boolean",
                nullable: false,
                defaultValue: false);

            migrationBuilder.AddColumn<DateTimeOffset>(
                name: "lockout_end",
                table: "local_admins",
                type: "timestamp with time zone",
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "normalized_email",
                table: "local_admins",
                type: "character varying(256)",
                maxLength: 256,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "normalized_user_name",
                table: "local_admins",
                type: "character varying(256)",
                maxLength: 256,
                nullable: true);

            migrationBuilder.AddColumn<string>(
                name: "phone_number",
                table: "local_admins",
                type: "text",
                nullable: true);

            migrationBuilder.AddColumn<bool>(
                name: "phone_number_confirmed",
                table: "local_admins",
                type: "boolean",
                nullable: false,
                defaultValue: false);

            migrationBuilder.AddColumn<string>(
                name: "security_stamp",
                table: "local_admins",
                type: "text",
                nullable: true);

            migrationBuilder.AddColumn<bool>(
                name: "two_factor_enabled",
                table: "local_admins",
                type: "boolean",
                nullable: false,
                defaultValue: false);

            migrationBuilder.AddColumn<string>(
                name: "user_name",
                table: "local_admins",
                type: "character varying(256)",
                maxLength: 256,
                nullable: true);

            migrationBuilder.Sql("""
                DO $$
                BEGIN
                    IF EXISTS (
                        SELECT 1 FROM local_admins
                        WHERE email IS NULL OR length(email) > 256 OR password_hash IS NULL
                           OR array_length(string_to_array(password_hash, '$'), 1) <> 4
                           OR split_part(password_hash, '$', 1) <> 'pbkdf2-sha512'
                           OR split_part(password_hash, '$', 2) <> '600000'
                           OR split_part(password_hash, '$', 3) !~ '^[A-Za-z0-9+/]{22}==$'
                           OR split_part(password_hash, '$', 4) !~ '^[A-Za-z0-9+/]{43}=$'
                    ) THEN
                        RAISE EXCEPTION 'An existing local account password hash cannot be converted to ASP.NET Core Identity format.';
                    END IF;
                    IF EXISTS (SELECT 1 FROM local_admins GROUP BY upper(email) HAVING count(*) > 1) THEN
                        RAISE EXCEPTION 'Local account emails collide after Identity normalization.';
                    END IF;
                END $$;

                WITH encoded AS (
                    SELECT id,
                           split_part(password_hash, '$', 2)::integer AS iterations,
                           decode(split_part(password_hash, '$', 3), 'base64') AS salt,
                           decode(split_part(password_hash, '$', 4), 'base64') AS subkey
                    FROM local_admins
                )
                UPDATE local_admins AS users
                SET password_hash = encode(
                    decode('01', 'hex') || int4send(2) || int4send(encoded.iterations)
                    || int4send(octet_length(encoded.salt)) || encoded.salt || encoded.subkey,
                    'base64'),
                    user_name = users.email,
                    normalized_user_name = upper(users.email),
                    normalized_email = upper(users.email),
                    email_confirmed = false,
                    security_stamp = md5(random()::text || clock_timestamp()::text),
                    concurrency_stamp = md5(random()::text || clock_timestamp()::text),
                    lockout_enabled = true,
                    access_failed_count = 0
                FROM encoded
                WHERE users.id = encoded.id;
                """);

            migrationBuilder.CreateTable(
                name: "identity_roles",
                columns: table => new
                {
                    id = table.Column<Guid>(type: "uuid", nullable: false),
                    name = table.Column<string>(type: "character varying(256)", maxLength: 256, nullable: true),
                    normalized_name = table.Column<string>(type: "character varying(256)", maxLength: 256, nullable: true),
                    concurrency_stamp = table.Column<string>(type: "text", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_identity_roles", x => x.id);
                });

            migrationBuilder.CreateTable(
                name: "identity_user_claims",
                columns: table => new
                {
                    id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    user_id = table.Column<Guid>(type: "uuid", nullable: false),
                    claim_type = table.Column<string>(type: "text", nullable: true),
                    claim_value = table.Column<string>(type: "text", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_identity_user_claims", x => x.id);
                    table.ForeignKey(
                        name: "FK_identity_user_claims_local_admins_user_id",
                        column: x => x.user_id,
                        principalTable: "local_admins",
                        principalColumn: "id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateTable(
                name: "identity_user_logins",
                columns: table => new
                {
                    login_provider = table.Column<string>(type: "text", nullable: false),
                    provider_key = table.Column<string>(type: "text", nullable: false),
                    provider_display_name = table.Column<string>(type: "text", nullable: true),
                    user_id = table.Column<Guid>(type: "uuid", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_identity_user_logins", x => new { x.login_provider, x.provider_key });
                    table.ForeignKey(
                        name: "FK_identity_user_logins_local_admins_user_id",
                        column: x => x.user_id,
                        principalTable: "local_admins",
                        principalColumn: "id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateTable(
                name: "identity_user_tokens",
                columns: table => new
                {
                    user_id = table.Column<Guid>(type: "uuid", nullable: false),
                    login_provider = table.Column<string>(type: "text", nullable: false),
                    name = table.Column<string>(type: "text", nullable: false),
                    value = table.Column<string>(type: "text", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_identity_user_tokens", x => new { x.user_id, x.login_provider, x.name });
                    table.ForeignKey(
                        name: "FK_identity_user_tokens_local_admins_user_id",
                        column: x => x.user_id,
                        principalTable: "local_admins",
                        principalColumn: "id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateTable(
                name: "identity_role_claims",
                columns: table => new
                {
                    id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    role_id = table.Column<Guid>(type: "uuid", nullable: false),
                    claim_type = table.Column<string>(type: "text", nullable: true),
                    claim_value = table.Column<string>(type: "text", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_identity_role_claims", x => x.id);
                    table.ForeignKey(
                        name: "FK_identity_role_claims_identity_roles_role_id",
                        column: x => x.role_id,
                        principalTable: "identity_roles",
                        principalColumn: "id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateTable(
                name: "identity_user_roles",
                columns: table => new
                {
                    user_id = table.Column<Guid>(type: "uuid", nullable: false),
                    role_id = table.Column<Guid>(type: "uuid", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_identity_user_roles", x => new { x.user_id, x.role_id });
                    table.ForeignKey(
                        name: "FK_identity_user_roles_identity_roles_role_id",
                        column: x => x.role_id,
                        principalTable: "identity_roles",
                        principalColumn: "id",
                        onDelete: ReferentialAction.Cascade);
                    table.ForeignKey(
                        name: "FK_identity_user_roles_local_admins_user_id",
                        column: x => x.user_id,
                        principalTable: "local_admins",
                        principalColumn: "id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateIndex(
                name: "email_index",
                table: "local_admins",
                column: "normalized_email",
                unique: true);

            migrationBuilder.CreateIndex(
                name: "UserNameIndex",
                table: "local_admins",
                column: "normalized_user_name",
                unique: true);

            migrationBuilder.CreateIndex(
                name: "IX_identity_role_claims_role_id",
                table: "identity_role_claims",
                column: "role_id");

            migrationBuilder.CreateIndex(
                name: "RoleNameIndex",
                table: "identity_roles",
                column: "normalized_name",
                unique: true);

            migrationBuilder.CreateIndex(
                name: "IX_identity_user_claims_user_id",
                table: "identity_user_claims",
                column: "user_id");

            migrationBuilder.CreateIndex(
                name: "IX_identity_user_logins_user_id",
                table: "identity_user_logins",
                column: "user_id");

            migrationBuilder.CreateIndex(
                name: "IX_identity_user_roles_role_id",
                table: "identity_user_roles",
                column: "role_id");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.Sql("""
                DO $$
                BEGIN
                    IF EXISTS (
                        SELECT 1 FROM local_admins
                        WHERE password_hash IS NOT NULL AND (
                            get_byte(decode(password_hash, 'base64'), 0) <> 1
                            OR get_byte(decode(password_hash, 'base64'), 1)::bigint * 16777216
                                + get_byte(decode(password_hash, 'base64'), 2)::bigint * 65536
                                + get_byte(decode(password_hash, 'base64'), 3)::bigint * 256
                                + get_byte(decode(password_hash, 'base64'), 4) <> 2
                            OR get_byte(decode(password_hash, 'base64'), 5)::bigint * 16777216
                                + get_byte(decode(password_hash, 'base64'), 6)::bigint * 65536
                                + get_byte(decode(password_hash, 'base64'), 7)::bigint * 256
                                + get_byte(decode(password_hash, 'base64'), 8) NOT BETWEEN 100000 AND 2000000
                            OR get_byte(decode(password_hash, 'base64'), 9)::bigint * 16777216
                                + get_byte(decode(password_hash, 'base64'), 10)::bigint * 65536
                                + get_byte(decode(password_hash, 'base64'), 11)::bigint * 256
                                + get_byte(decode(password_hash, 'base64'), 12) <> 16
                            OR octet_length(decode(password_hash, 'base64')) <> 61
                        )
                    ) THEN
                        RAISE EXCEPTION 'An Identity password hash cannot be converted to the previous format.';
                    END IF;
                END $$;

                WITH decoded AS (
                    SELECT id, decode(password_hash, 'base64') AS data
                    FROM local_admins WHERE password_hash IS NOT NULL
                ), parts AS (
                    SELECT id, data,
                        get_byte(data, 5)::bigint * 16777216 + get_byte(data, 6)::bigint * 65536
                            + get_byte(data, 7)::bigint * 256 + get_byte(data, 8)::bigint AS iterations,
                        get_byte(data, 9)::bigint * 16777216 + get_byte(data, 10)::bigint * 65536
                            + get_byte(data, 11)::bigint * 256 + get_byte(data, 12)::bigint AS salt_length
                    FROM decoded
                )
                UPDATE local_admins AS users
                SET password_hash = 'pbkdf2-sha512$' || parts.iterations::text || '$'
                    || encode(substring(parts.data FROM 14 FOR parts.salt_length::integer), 'base64') || '$'
                    || encode(substring(parts.data FROM 14 + parts.salt_length::integer), 'base64')
                FROM parts WHERE users.id = parts.id;
                """);

            migrationBuilder.DropTable(
                name: "identity_role_claims");

            migrationBuilder.DropTable(
                name: "identity_user_claims");

            migrationBuilder.DropTable(
                name: "identity_user_logins");

            migrationBuilder.DropTable(
                name: "identity_user_roles");

            migrationBuilder.DropTable(
                name: "identity_user_tokens");

            migrationBuilder.DropTable(
                name: "identity_roles");

            migrationBuilder.DropIndex(
                name: "email_index",
                table: "local_admins");

            migrationBuilder.DropIndex(
                name: "UserNameIndex",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "access_failed_count",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "concurrency_stamp",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "email_confirmed",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "lockout_enabled",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "lockout_end",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "normalized_email",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "normalized_user_name",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "phone_number",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "phone_number_confirmed",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "security_stamp",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "two_factor_enabled",
                table: "local_admins");

            migrationBuilder.DropColumn(
                name: "user_name",
                table: "local_admins");

            migrationBuilder.AlterColumn<string>(
                name: "password_hash",
                table: "local_admins",
                type: "text",
                nullable: false,
                defaultValue: "",
                oldClrType: typeof(string),
                oldType: "text",
                oldNullable: true);

            migrationBuilder.AlterColumn<string>(
                name: "email",
                table: "local_admins",
                type: "text",
                nullable: false,
                defaultValue: "",
                oldClrType: typeof(string),
                oldType: "character varying(256)",
                oldMaxLength: 256,
                oldNullable: true);

            migrationBuilder.AddUniqueConstraint(
                name: "local_admins_email_key",
                table: "local_admins",
                column: "email");
        }
    }
}
