-- ===========================================================================
-- Incendios: tablas de paso con la afectacion agregada por municipio
-- ---------------------------------------------------------------------------
-- El tablero de incendios dejo de dibujar el detalle predial. Antes bajaba al
-- navegador un GeoPackage de 3,6 MB con los puntos del censo pecuario y los
-- poligonos catastrales, y el navegador los agregaba en vivo con SQLite
-- compilado a WebAssembly. Eso publicaba la ubicacion exacta de cada predio
-- ganadero para responder una pregunta que es municipal, y obligaba a que el
-- conteo lo hiciera el cliente.
--
-- Ahora la unidad de publicacion es el municipio. El cruce predial se hace en
-- el escritorio -es el que produce el libro de Excel del contrato- y aqui se
-- deposita ya agregado. Del detalle solo sobrevive el poligono de la cicatriz,
-- que no identifica a nadie y sale de observatorio.incendios.
--
-- Dos tablas y no una porque son dos granos distintos:
--
--   incendios_municipio            un renglon por (evento, ventana, municipio)
--   incendios_municipio_severidad  lo mismo abierto por severidad y por rango
--                                  de afectacion del terreno
--
-- La ventana 'acumulado' NO es la suma de las otras tres. Las hectareas si se
-- suman -cada ventana viene recortada contra lo ya reportado-, pero un predio
-- quemado en dos ventanas es un predio, no dos, y su inventario se cuenta una
-- vez. Por eso el acumulado lo calcula el ETL desde el detalle predial y se
-- guarda como una ventana mas, en lugar de dejar que la vista lo sume mal.
--
-- Ejecutar:
--   psql -h localhost -U postgres -d uspl -f sql/002_incendios_municipal.sql
-- ===========================================================================

create schema if not exists observatorio;

-- ---------------------------------------------------------------------------
-- Afectacion por municipio
-- ---------------------------------------------------------------------------
create table if not exists observatorio.incendios_municipio (
    evento              text    not null,
    ventana             text    not null,
    orden_ventana       int     not null default 0,
    periodo             text,
    fecha_inicio        date,
    fecha_fin           date,

    divipola            text    not null,
    municipio           text    not null,
    dpto_ccdgo          text    not null,
    departamento        text    not null,

    -- Cicatriz satelital. Sale de observatorio.incendios, no del Excel.
    --
    -- No hay columna de focos termicos. observatorio.incendios.n_focos cuenta
    -- las detecciones FIRMS cercanas a CADA cicatriz, y una misma deteccion
    -- esta cerca de varias: sumarlas por municipio contaria el mismo foco
    -- muchas veces. El dato sigue disponible por cicatriz, en el mapa, que es
    -- donde significa lo que dice.
    ha_cicatriz         numeric(14,2) not null default 0,
    poligonos           int           not null default 0,

    -- Universo A: predio pecuario del censo 2C 2025, identificado por SIT.
    predios_sit         int not null default 0,
    bovinos             int not null default 0,
    bufalinos           int not null default 0,
    equinos             int not null default 0,
    porcinos            int not null default 0,
    ovinos              int not null default 0,
    caprinos            int not null default 0,
    otros               int not null default 0,
    animales            int not null default 0,

    -- Universo B: terreno catastral. No se suma con el anterior.
    terrenos            int           not null default 0,
    ha_quemada_catastro numeric(14,2) not null default 0,
    ha_terreno          numeric(14,2) not null default 0,

    actualizado         timestamptz not null default now(),

    constraint incendios_municipio_pk primary key (evento, ventana, divipola)
);

comment on table observatorio.incendios_municipio is
    'Tabla de paso: afectacion por incendios agregada a municipio. La publica etl/cargar_incendios.py.';
comment on column observatorio.incendios_municipio.ventana is
    'Corte temporal dentro del evento. La ventana acumulado es la unica sin doble conteo; la calcula el ETL desde el detalle predial.';
comment on column observatorio.incendios_municipio.animales is
    'Suma de las siete cadenas. Inventario EXPUESTO, nunca mortalidad.';
comment on column observatorio.incendios_municipio.terrenos is
    'Terrenos catastrales que intersecan la cicatriz. Otro universo: no se suma con predios_sit.';

create index if not exists incendios_municipio_evento_idx
    on observatorio.incendios_municipio (evento, ventana);

-- ---------------------------------------------------------------------------
-- Lo mismo, abierto por severidad dominante y rango de afectacion
-- ---------------------------------------------------------------------------
create table if not exists observatorio.incendios_municipio_severidad (
    evento              text not null,
    ventana             text not null,
    divipola            text not null,
    municipio           text not null,
    severidad           text not null,
    rango               text not null,

    predios_sit         int not null default 0,
    bovinos             int not null default 0,
    bufalinos           int not null default 0,
    equinos             int not null default 0,
    porcinos            int not null default 0,
    ovinos              int not null default 0,
    caprinos            int not null default 0,
    otros               int not null default 0,
    animales            int not null default 0,
    ha_quemada_catastro numeric(14,2) not null default 0,

    actualizado         timestamptz not null default now(),

    constraint incendios_municipio_severidad_pk
        primary key (evento, ventana, divipola, severidad, rango)
);

comment on table observatorio.incendios_municipio_severidad is
    'Predios y animales expuestos por severidad dominante de la cicatriz y por rango de terreno quemado.';
comment on column observatorio.incendios_municipio_severidad.rango is
    'Porcentaje del TERRENO CATASTRAL quemado. No aplica a la cicatriz, que no pertenece a un terreno.';

create index if not exists incendios_municipio_severidad_evento_idx
    on observatorio.incendios_municipio_severidad (evento, ventana);

-- ---------------------------------------------------------------------------
-- Totales departamentales
-- ---------------------------------------------------------------------------
-- Las hectareas y los terrenos se suman; los predios y los animales tambien,
-- pero solo DENTRO de una ventana. Entre ventanas no: para eso esta la fila
-- acumulado, que ya viene sin doble conteo desde el ETL.
create or replace view observatorio.v_incendios_departamento as
select evento,
       ventana,
       min(orden_ventana)               as orden_ventana,
       min(periodo)                     as periodo,
       dpto_ccdgo,
       min(departamento)                as departamento,
       count(*) filter (where ha_cicatriz > 0) as municipios_con_cicatriz,
       sum(ha_cicatriz)                 as ha_cicatriz,
       sum(poligonos)                   as poligonos,
       sum(predios_sit)                 as predios_sit,
       sum(bovinos)                     as bovinos,
       sum(bufalinos)                   as bufalinos,
       sum(equinos)                     as equinos,
       sum(porcinos)                    as porcinos,
       sum(ovinos)                      as ovinos,
       sum(caprinos)                    as caprinos,
       sum(otros)                       as otros,
       sum(animales)                    as animales,
       sum(terrenos)                    as terrenos,
       sum(ha_quemada_catastro)         as ha_quemada_catastro,
       sum(ha_terreno)                  as ha_terreno,
       max(actualizado)                 as actualizado
from observatorio.incendios_municipio
group by evento, ventana, dpto_ccdgo;

comment on view observatorio.v_incendios_departamento is
    'Totales departamentales por ventana. Sumar entre ventanas solo es valido para hectareas y terrenos.';

-- Que eventos de incendios hay publicados y desde cuando.
--
-- El departamento del evento es el que concentra las hectareas, no el primero
-- por orden alfabetico: una cicatriz de 13 ha desbordada al vecino haria que un
-- evento del Tolima se anunciara como de Caldas.
create or replace view observatorio.v_incendios_eventos as
select e.evento,
       (select m.departamento
          from observatorio.incendios_municipio m
         where m.evento = e.evento
         group by m.departamento
         order by sum(m.ha_cicatriz) desc
         limit 1)                       as departamento,
       count(distinct e.ventana)        as ventanas,
       count(distinct e.divipola)       as municipios,
       min(e.fecha_inicio)              as desde,
       max(e.fecha_fin)                 as hasta,
       max(e.actualizado)               as actualizado
from observatorio.incendios_municipio e
group by e.evento;
