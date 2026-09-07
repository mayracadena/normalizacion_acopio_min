-- ===========================================================================
-- Tabla de reportes del Observatorio
-- ---------------------------------------------------------------------------
-- Las secciones del Observatorio publican productos analiticos ya agregados:
-- el cruce SAR x catastro x produccion de las inundaciones, el balance de
-- incendios, el de un sismo. Cada uno trae sus propios cortes y no comparte
-- columnas con los demas, asi que una tabla por producto significaria una
-- migracion cada vez que aparece una emergencia nueva.
--
-- Por eso se guarda un bloque por fila con el contenido en jsonb. La llave
-- (dominio, evento, bloque) es lo que la API consulta; el jsonb es opaco para
-- la base y lo interpreta el servicio que lo publica.
--
-- Ejecutar:
--   psql -h localhost -U postgres -d uspl -f sql/001_observatorio_reporte.sql
-- ===========================================================================

create schema if not exists observatorio;

create table if not exists observatorio.reporte (
    id          bigserial primary key,
    dominio     text        not null,
    evento      text        not null,
    bloque      text        not null,
    datos       jsonb       not null,
    actualizado timestamptz not null default now(),
    constraint reporte_unico unique (dominio, evento, bloque)
);

comment on table  observatorio.reporte is
    'Bloques agregados que alimentan las secciones del Observatorio. Un bloque por fila.';
comment on column observatorio.reporte.dominio is
    'Familia del producto: inundaciones, incendios, sismo.';
comment on column observatorio.reporte.evento is
    'Identificador del evento concreto, p. ej. lluvias-2026-07.';
comment on column observatorio.reporte.bloque is
    'Nombre del corte dentro del reporte: general, totales, municipal_ranking_full...';
comment on column observatorio.reporte.datos is
    'Contenido del bloque. Suele ser un arreglo de filas o un objeto de totales.';

create index if not exists reporte_dominio_evento_idx
    on observatorio.reporte (dominio, evento);

-- Vista de conveniencia: que eventos hay publicados y desde cuando.
create or replace view observatorio.v_reporte_eventos as
select dominio,
       evento,
       count(*)          as bloques,
       max(actualizado)  as actualizado
from observatorio.reporte
group by dominio, evento;

comment on view observatorio.v_reporte_eventos is
    'Inventario de reportes publicados, para saber que puede servir la API.';
