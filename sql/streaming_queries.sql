-- =============================================================================
-- Prueba Técnica Tigo — Prepaid Commercial Analytics Intern
-- Base de datos: DB Streaming (suscriptores_netflix, suscriptores_amazon,
--                suscriptores_disney, suscriptores_hbo)
-- Estándar SQL ANSI (compatible con PostgreSQL, BigQuery, SQL Server, DuckDB)
-- =============================================================================

-- -----------------------------------------------------------------------------
-- Literal a) Suscriptores que tienen Netflix y que también son suscriptores
--            de HBO Max. (Intersección de conjuntos -> INNER JOIN)
-- -----------------------------------------------------------------------------
SELECT
    n.Cliente,
    n.Plataforma AS plataforma_netflix,
    n.Precio     AS precio_netflix,
    h.Plataforma AS plataforma_hbo,
    h.Precio     AS precio_hbo
FROM suscriptores_netflix AS n
INNER JOIN suscriptores_hbo AS h
    ON n.Cliente = h.Cliente
ORDER BY n.Cliente;

-- -----------------------------------------------------------------------------
-- Literal b) Suscriptores que sólo tienen Amazon Prime Video y no tienen
--            Netflix. (Diferencia A - B -> LEFT JOIN ... WHERE B.Key IS NULL)
-- -----------------------------------------------------------------------------
SELECT
    a.Cliente,
    a.Plataforma,
    a.Precio
FROM suscriptores_amazon AS a
LEFT JOIN suscriptores_netflix AS n
    ON a.Cliente = n.Cliente
WHERE n.Cliente IS NULL
ORDER BY a.Cliente;

-- -----------------------------------------------------------------------------
-- Literal c) Suscriptores de Netflix y suscriptores de Disney + que también
--            están suscritos a Netflix. (Conjunto completo A + intersección B
--            -> LEFT JOIN)
-- -----------------------------------------------------------------------------
SELECT
    n.Cliente,
    n.Plataforma AS plataforma_netflix,
    n.Precio     AS precio_netflix,
    d.Plataforma AS plataforma_disney,
    d.Precio     AS precio_disney
FROM suscriptores_netflix AS n
LEFT JOIN suscriptores_disney AS d
    ON n.Cliente = d.Cliente
ORDER BY n.Cliente;
