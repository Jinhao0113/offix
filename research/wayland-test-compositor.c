/*
 * Self-contained headless Wayland compositor for automated Office-on-Wayland
 * verification (rendering, windowing, popups, HiDPI fractional scaling,
 * zwp_text_input_v3 CJK IME, wl_data_device clipboard, zxdg_exporter_v2,
 * and xdg_activation_v1).
 */

#define _GNU_SOURCE
#include <errno.h>
#include <fcntl.h>
#include <linux/input-event-codes.h>
#include <math.h>
#include <poll.h>
#include <signal.h>
#include <stdbool.h>
#include <stdint.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <sys/mman.h>
#include <sys/socket.h>
#include <sys/stat.h>
#include <sys/un.h>
#include <time.h>
#include <unistd.h>

#include <wayland-server.h>
#include <wayland-server-protocol.h>
#include <xkbcommon/xkbcommon.h>

#include "fractional-scale-v1-server-protocol.h"
#include "text-input-unstable-v3-server-protocol.h"
#include "viewporter-server-protocol.h"
#include "xdg-activation-v1-server-protocol.h"
#include "xdg-foreign-unstable-v2-server-protocol.h"
#include "xdg-output-unstable-v1-server-protocol.h"
#include "xdg-shell-server-protocol.h"

struct comp_surface;

struct comp_data_source {
    struct wl_resource *resource;
    struct wl_list link;
    char *mimes[32];
    int mime_count;
};

struct comp_surface {
    uint32_t id;
    struct wl_client *client;
    struct wl_resource *wl_surface;
    struct wl_resource *xdg_surface;
    struct wl_resource *xdg_toplevel;
    struct wl_resource *wl_subsurface;
    struct wl_resource *wp_viewport;
    struct wl_resource *wp_fractional_scale;
    struct wl_resource *zxdg_exported;
    struct wl_list link;

    bool initial_configure_sent;
    bool mapped;
    bool maximized;
    bool fullscreen;
    bool minimized;

    char title[512];
    char app_id[256];
    char exported_handle[128];
    char activated_token[256];

    struct comp_surface *parent_toplevel;
    struct comp_surface *sub_parent;
    int32_t sub_x, sub_y;

    int32_t geom_x, geom_y, geom_w, geom_h;
    double vp_src_x, vp_src_y, vp_src_w, vp_src_h;
    int32_t vp_dst_w, vp_dst_h;
    int32_t buffer_scale;

    struct wl_resource *pending_buffer;
    bool has_pending_buffer;
    struct wl_resource *frame_cb;

    uint32_t *pixels;
    int32_t buf_w, buf_h;
};

struct client_seat_res {
    struct wl_client *client;
    struct wl_resource *pointer;
    struct wl_resource *keyboard;
    struct wl_resource *text_input;
    struct wl_resource *data_device;
    bool ime_enabled;
    int32_t ime_x, ime_y, ime_w, ime_h;
    int32_t pending_ime_x, pending_ime_y, pending_ime_w, pending_ime_h;
    bool pending_ime_enabled;
    uint32_t ime_commit_serial;
    struct wl_list link;
};

static struct {
    struct wl_display *display;
    struct wl_event_loop *loop;
    int phys_w, phys_h;
    double scale;
    int logical_w, logical_h;

    uint32_t next_surface_id;
    uint32_t next_export_id;
    uint32_t next_token_id;
    struct wl_list surfaces;
    struct wl_list client_seats;
    struct wl_list data_sources;

    struct comp_surface *kb_focus;
    struct comp_surface *ptr_focus;
    double ptr_sx, ptr_sy;

    struct comp_data_source *selection_client_source;
    char *host_clip_text;
    size_t host_clip_len;

    char *keymap_str;
    size_t keymap_size;

    int ctrl_fd;
    char ctrl_path[256];
} G;

static uint32_t now_ms(void)
{
    struct timespec ts;
    clock_gettime(CLOCK_MONOTONIC, &ts);
    return (uint32_t)(ts.tv_sec * 1000 + ts.tv_nsec / 1000000);
}

static void noop_destroy(struct wl_client *client, struct wl_resource *resource)
{
    (void)client;
    wl_resource_destroy(resource);
}

static struct client_seat_res *get_client_seat(struct wl_client *client, bool create)
{
    struct client_seat_res *cs;
    wl_list_for_each(cs, &G.client_seats, link) {
        if (cs->client == client)
            return cs;
    }
    if (!create)
        return NULL;
    cs = calloc(1, sizeof(*cs));
    cs->client = client;
    wl_list_insert(G.client_seats.prev, &cs->link);
    return cs;
}

static struct comp_surface *find_surface_by_id(uint32_t id)
{
    struct comp_surface *s;
    wl_list_for_each(s, &G.surfaces, link) {
        if (s->id == id)
            return s;
    }
    return NULL;
}

/* ---------------- XDG Shell configure & focus ---------------- */

static void send_toplevel_configure(struct comp_surface *s, int32_t w, int32_t h)
{
    struct wl_array states;
    uint32_t *st;

    if (!s->xdg_toplevel || !s->xdg_surface)
        return;

    wl_array_init(&states);
    if (s->maximized) {
        st = wl_array_add(&states, sizeof(*st));
        *st = XDG_TOPLEVEL_STATE_MAXIMIZED;
    }
    if (s->fullscreen) {
        st = wl_array_add(&states, sizeof(*st));
        *st = XDG_TOPLEVEL_STATE_FULLSCREEN;
    }
    if (G.kb_focus == s) {
        st = wl_array_add(&states, sizeof(*st));
        *st = XDG_TOPLEVEL_STATE_ACTIVATED;
    }

    xdg_toplevel_send_configure(s->xdg_toplevel, w, h, &states);
    wl_array_release(&states);
    xdg_surface_send_configure(s->xdg_surface, wl_display_next_serial(G.display));
    s->initial_configure_sent = true;
}

static void focus_surface(struct comp_surface *s)
{
    struct wl_array keys;
    struct client_seat_res *cs;

    if (G.kb_focus == s)
        return;

    if (G.kb_focus && G.kb_focus->wl_surface) {
        cs = get_client_seat(G.kb_focus->client, false);
        if (cs && cs->text_input)
            zwp_text_input_v3_send_leave(cs->text_input, G.kb_focus->wl_surface);
        if (cs && cs->keyboard)
            wl_keyboard_send_leave(cs->keyboard, wl_display_next_serial(G.display), G.kb_focus->wl_surface);
    }

    G.kb_focus = s;
    if (!s || !s->wl_surface)
        return;

    cs = get_client_seat(s->client, false);
    if (cs && cs->keyboard) {
        wl_array_init(&keys);
        wl_keyboard_send_enter(cs->keyboard, wl_display_next_serial(G.display), s->wl_surface, &keys);
        wl_array_release(&keys);
        wl_keyboard_send_modifiers(cs->keyboard, wl_display_next_serial(G.display), 0, 0, 0, 0);
    }
    if (cs && cs->text_input) {
        zwp_text_input_v3_send_enter(cs->text_input, s->wl_surface);
    }
}

/* ---------------- wl_region ---------------- */

static void region_add(struct wl_client *c, struct wl_resource *r, int32_t x, int32_t y, int32_t w, int32_t h)
{
    (void)c; (void)r; (void)x; (void)y; (void)w; (void)h;
}

static const struct wl_region_interface region_impl = {
    .destroy = noop_destroy,
    .add = region_add,
    .subtract = region_add,
};

/* ---------------- wl_surface & wl_compositor ---------------- */

static void surface_res_destroy(struct wl_resource *res)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    struct comp_surface *iter;
    if (!s)
        return;
    if (G.kb_focus == s)
        G.kb_focus = NULL;
    if (G.ptr_focus == s)
        G.ptr_focus = NULL;
    wl_list_for_each(iter, &G.surfaces, link) {
        if (iter->parent_toplevel == s)
            iter->parent_toplevel = NULL;
        if (iter->sub_parent == s)
            iter->sub_parent = NULL;
    }
    wl_list_remove(&s->link);
    free(s->pixels);
    free(s);
}

static void surface_attach(struct wl_client *c, struct wl_resource *r,
                           struct wl_resource *buffer, int32_t x, int32_t y)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c; (void)x; (void)y;
    s->pending_buffer = buffer;
    s->has_pending_buffer = true;
}

static void surface_damage(struct wl_client *c, struct wl_resource *r,
                           int32_t x, int32_t y, int32_t w, int32_t h)
{
    (void)c; (void)r; (void)x; (void)y; (void)w; (void)h;
}

static void surface_frame(struct wl_client *c, struct wl_resource *r, uint32_t cb_id)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    struct wl_resource *cb = wl_resource_create(c, &wl_callback_interface, 1, cb_id);
    if (s->frame_cb) {
        wl_callback_send_done(s->frame_cb, now_ms());
        wl_resource_destroy(s->frame_cb);
    }
    s->frame_cb = cb;
}

static void surface_set_region(struct wl_client *c, struct wl_resource *r, struct wl_resource *reg)
{
    (void)c; (void)r; (void)reg;
}

static void surface_set_int(struct wl_client *c, struct wl_resource *r, int32_t v)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s && v > 0)
        s->buffer_scale = v;
}

static void surface_offset(struct wl_client *c, struct wl_resource *r, int32_t x, int32_t y)
{
    (void)c; (void)r; (void)x; (void)y;
}

static void surface_commit(struct wl_client *c, struct wl_resource *r)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    bool was_mapped = s->mapped;
    (void)c;

    if (s->xdg_toplevel && !s->initial_configure_sent) {
        send_toplevel_configure(s, s->maximized ? G.logical_w : 0, s->maximized ? G.logical_h : 0);
    }

    if (s->has_pending_buffer) {
        s->has_pending_buffer = false;
        if (!s->pending_buffer) {
            s->mapped = false;
            free(s->pixels);
            s->pixels = NULL;
            s->buf_w = s->buf_h = 0;
        } else {
            struct wl_shm_buffer *shm = wl_shm_buffer_get(s->pending_buffer);
            if (shm) {
                int32_t w = wl_shm_buffer_get_width(shm);
                int32_t h = wl_shm_buffer_get_height(shm);
                int32_t stride = wl_shm_buffer_get_stride(shm);
                uint32_t fmt = wl_shm_buffer_get_format(shm);
                const uint8_t *src;

                wl_shm_buffer_begin_access(shm);
                src = wl_shm_buffer_get_data(shm);
                if (w > 0 && h > 0 && src) {
                    if (s->buf_w != w || s->buf_h != h || !s->pixels) {
                        free(s->pixels);
                        s->pixels = malloc((size_t)w * (size_t)h * 4);
                        s->buf_w = w;
                        s->buf_h = h;
                    }
                    if (s->pixels) {
                        for (int32_t y = 0; y < h; y++) {
                            const uint32_t *row = (const uint32_t *)(src + (size_t)y * (size_t)stride);
                            uint32_t *dst = s->pixels + (size_t)y * (size_t)w;
                            if (fmt == WL_SHM_FORMAT_XRGB8888) {
                                for (int32_t x = 0; x < w; x++)
                                    dst[x] = row[x] | 0xff000000u;
                            } else {
                                memcpy(dst, row, (size_t)w * 4);
                            }
                        }
                        s->mapped = true;
                    }
                }
                wl_shm_buffer_end_access(shm);
            }
            wl_buffer_send_release(s->pending_buffer);
            s->pending_buffer = NULL;
        }
    }

    if (s->frame_cb) {
        wl_callback_send_done(s->frame_cb, now_ms());
        wl_resource_destroy(s->frame_cb);
        s->frame_cb = NULL;
    }

    if (!was_mapped && s->mapped && s->xdg_toplevel) {
        /* Move newly mapped toplevel to top of Z-order and focus it. */
        wl_list_remove(&s->link);
        wl_list_insert(G.surfaces.prev, &s->link);
        focus_surface(s);
    }
}

static const struct wl_surface_interface surface_impl = {
    .destroy = noop_destroy,
    .attach = surface_attach,
    .damage = surface_damage,
    .frame = surface_frame,
    .set_opaque_region = surface_set_region,
    .set_input_region = surface_set_region,
    .commit = surface_commit,
    .set_buffer_transform = surface_set_int,
    .set_buffer_scale = surface_set_int,
    .damage_buffer = surface_damage,
    .offset = surface_offset,
};

static void comp_create_surface(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct comp_surface *s = calloc(1, sizeof(*s));
    s->id = ++G.next_surface_id;
    s->client = client;
    s->buffer_scale = 1;
    s->wl_surface = wl_resource_create(client, &wl_surface_interface, wl_resource_get_version(res), id);
    wl_resource_set_implementation(s->wl_surface, &surface_impl, s, surface_res_destroy);
    wl_list_insert(G.surfaces.prev, &s->link);
}

static void comp_create_region(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct wl_resource *r = wl_resource_create(client, &wl_region_interface, wl_resource_get_version(res), id);
    wl_resource_set_implementation(r, &region_impl, NULL, NULL);
}

static const struct wl_compositor_interface compositor_impl = {
    .create_surface = comp_create_surface,
    .create_region = comp_create_region,
};

static void bind_compositor(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data;
    struct wl_resource *r = wl_resource_create(client, &wl_compositor_interface, version < 6 ? version : 6, id);
    wl_resource_set_implementation(r, &compositor_impl, NULL, NULL);
}

/* ---------------- wl_subcompositor ---------------- */

static void sub_res_destroy(struct wl_resource *res)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    if (s) {
        s->wl_subsurface = NULL;
        s->sub_parent = NULL;
    }
}

static void sub_set_position(struct wl_client *c, struct wl_resource *r, int32_t x, int32_t y)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s) {
        s->sub_x = x;
        s->sub_y = y;
    }
}

static void sub_place_above(struct wl_client *c, struct wl_resource *r, struct wl_resource *sib_res)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    struct comp_surface *sib = sib_res ? wl_resource_get_user_data(sib_res) : NULL;
    (void)c;
    if (!s || !sib || s == sib)
        return;
    wl_list_remove(&s->link);
    wl_list_insert(&sib->link, &s->link);
}

static void sub_place_below(struct wl_client *c, struct wl_resource *r, struct wl_resource *sib_res)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    struct comp_surface *sib = sib_res ? wl_resource_get_user_data(sib_res) : NULL;
    (void)c;
    if (!s || !sib || s == sib)
        return;
    wl_list_remove(&s->link);
    wl_list_insert(sib->link.prev, &s->link);
}

static void sub_sync_noop(struct wl_client *c, struct wl_resource *r)
{
    (void)c; (void)r;
}

static const struct wl_subsurface_interface subsurface_impl = {
    .destroy = noop_destroy,
    .set_position = sub_set_position,
    .place_above = sub_place_above,
    .place_below = sub_place_below,
    .set_sync = sub_sync_noop,
    .set_desync = sub_sync_noop,
};

static void subcomp_get_subsurface(struct wl_client *client, struct wl_resource *res,
                                   uint32_t id, struct wl_resource *surface_res,
                                   struct wl_resource *parent_res)
{
    struct comp_surface *s = wl_resource_get_user_data(surface_res);
    struct comp_surface *p = wl_resource_get_user_data(parent_res);
    struct wl_resource *sub = wl_resource_create(client, &wl_subsurface_interface, wl_resource_get_version(res), id);
    s->wl_subsurface = sub;
    s->sub_parent = p;
    wl_resource_set_implementation(sub, &subsurface_impl, s, sub_res_destroy);
}

static const struct wl_subcompositor_interface subcompositor_impl = {
    .destroy = noop_destroy,
    .get_subsurface = subcomp_get_subsurface,
};

static void bind_subcompositor(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data;
    struct wl_resource *r = wl_resource_create(client, &wl_subcompositor_interface, 1, id);
    (void)version;
    wl_resource_set_implementation(r, &subcompositor_impl, NULL, NULL);
}

/* ---------------- wp_viewporter ---------------- */

static void vp_res_destroy(struct wl_resource *res)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    if (s) {
        s->wp_viewport = NULL;
        s->vp_dst_w = s->vp_dst_h = 0;
        s->vp_src_w = s->vp_src_h = 0;
    }
}

static void vp_set_source(struct wl_client *c, struct wl_resource *r,
                          wl_fixed_t x, wl_fixed_t y, wl_fixed_t w, wl_fixed_t h)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s) {
        s->vp_src_x = wl_fixed_to_double(x);
        s->vp_src_y = wl_fixed_to_double(y);
        s->vp_src_w = wl_fixed_to_double(w);
        s->vp_src_h = wl_fixed_to_double(h);
    }
}

static void vp_set_destination(struct wl_client *c, struct wl_resource *r, int32_t w, int32_t h)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s) {
        s->vp_dst_w = w > 0 ? w : 0;
        s->vp_dst_h = h > 0 ? h : 0;
    }
}

static const struct wp_viewport_interface viewport_impl = {
    .destroy = noop_destroy,
    .set_source = vp_set_source,
    .set_destination = vp_set_destination,
};

static void viewporter_get_viewport(struct wl_client *client, struct wl_resource *res,
                                    uint32_t id, struct wl_resource *surface_res)
{
    struct comp_surface *s = wl_resource_get_user_data(surface_res);
    struct wl_resource *vp = wl_resource_create(client, &wp_viewport_interface, wl_resource_get_version(res), id);
    s->wp_viewport = vp;
    wl_resource_set_implementation(vp, &viewport_impl, s, vp_res_destroy);
}

static const struct wp_viewporter_interface viewporter_impl = {
    .destroy = noop_destroy,
    .get_viewport = viewporter_get_viewport,
};

static void bind_viewporter(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data; (void)version;
    struct wl_resource *r = wl_resource_create(client, &wp_viewporter_interface, 1, id);
    wl_resource_set_implementation(r, &viewporter_impl, NULL, NULL);
}

/* ---------------- wp_fractional_scale_manager_v1 ---------------- */

static void frac_res_destroy(struct wl_resource *res)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    if (s)
        s->wp_fractional_scale = NULL;
}

static const struct wp_fractional_scale_v1_interface frac_scale_impl = {
    .destroy = noop_destroy,
};

static void frac_mgr_get_scale(struct wl_client *client, struct wl_resource *res,
                               uint32_t id, struct wl_resource *surface_res)
{
    struct comp_surface *s = wl_resource_get_user_data(surface_res);
    struct wl_resource *fs = wl_resource_create(client, &wp_fractional_scale_v1_interface,
                                                wl_resource_get_version(res), id);
    s->wp_fractional_scale = fs;
    wl_resource_set_implementation(fs, &frac_scale_impl, s, frac_res_destroy);
    wp_fractional_scale_v1_send_preferred_scale(fs, (uint32_t)lround(G.scale * 120.0));
}

static const struct wp_fractional_scale_manager_v1_interface frac_mgr_impl = {
    .destroy = noop_destroy,
    .get_fractional_scale = frac_mgr_get_scale,
};

static void bind_frac_mgr(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data; (void)version;
    struct wl_resource *r = wl_resource_create(client, &wp_fractional_scale_manager_v1_interface, 1, id);
    wl_resource_set_implementation(r, &frac_mgr_impl, NULL, NULL);
}

/* ---------------- wl_output & zxdg_output_manager_v1 ---------------- */

static const struct wl_output_interface output_impl = {
    .release = noop_destroy,
};

static void bind_output(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data;
    uint32_t v = version < 2 ? version : 2;
    struct wl_resource *r = wl_resource_create(client, &wl_output_interface, v, id);
    wl_resource_set_implementation(r, &output_impl, NULL, NULL);
    wl_output_send_geometry(r, 0, 0, 340, 270, WL_OUTPUT_SUBPIXEL_NONE, "Offix", "HeadlessWL", WL_OUTPUT_TRANSFORM_NORMAL);
    wl_output_send_mode(r, WL_OUTPUT_MODE_CURRENT | WL_OUTPUT_MODE_PREFERRED, G.phys_w, G.phys_h, 60000);
    if (v >= 2) {
        wl_output_send_scale(r, (int32_t)ceil(G.scale));
        wl_output_send_done(r);
    }
}

static const struct zxdg_output_v1_interface xdg_output_impl = {
    .destroy = noop_destroy,
};

static void xdg_out_mgr_get(struct wl_client *client, struct wl_resource *res,
                            uint32_t id, struct wl_resource *output_res)
{
    uint32_t v = wl_resource_get_version(res);
    struct wl_resource *xo = wl_resource_create(client, &zxdg_output_v1_interface, v, id);
    wl_resource_set_implementation(xo, &xdg_output_impl, NULL, NULL);
    if (v >= 2) {
        zxdg_output_v1_send_name(xo, "WL-1");
        zxdg_output_v1_send_description(xo, "Offix Headless Wayland Display");
    }
    zxdg_output_v1_send_logical_position(xo, 0, 0);
    zxdg_output_v1_send_logical_size(xo, G.logical_w, G.logical_h);
    if (v < 3)
        zxdg_output_v1_send_done(xo);
    else if (output_res && wl_resource_get_version(output_res) >= 2)
        wl_output_send_done(output_res);
}

static const struct zxdg_output_manager_v1_interface xdg_out_mgr_impl = {
    .destroy = noop_destroy,
    .get_xdg_output = xdg_out_mgr_get,
};

static void bind_xdg_out_mgr(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data;
    uint32_t v = version < 3 ? version : 3;
    struct wl_resource *r = wl_resource_create(client, &zxdg_output_manager_v1_interface, v, id);
    wl_resource_set_implementation(r, &xdg_out_mgr_impl, NULL, NULL);
}

/* ---------------- xdg_wm_base ---------------- */

static void pos_set2(struct wl_client *c, struct wl_resource *r, int32_t a, int32_t b)
{
    (void)c; (void)r; (void)a; (void)b;
}
static void pos_set4(struct wl_client *c, struct wl_resource *r, int32_t a, int32_t b, int32_t w, int32_t h)
{
    (void)c; (void)r; (void)a; (void)b; (void)w; (void)h;
}
static void pos_set1(struct wl_client *c, struct wl_resource *r, uint32_t a)
{
    (void)c; (void)r; (void)a;
}
static void pos_set0(struct wl_client *c, struct wl_resource *r)
{
    (void)c; (void)r;
}

static const struct xdg_positioner_interface positioner_impl = {
    .destroy = noop_destroy,
    .set_size = pos_set2,
    .set_anchor_rect = pos_set4,
    .set_anchor = pos_set1,
    .set_gravity = pos_set1,
    .set_constraint_adjustment = pos_set1,
    .set_offset = pos_set2,
    .set_reactive = pos_set0,
    .set_parent_size = pos_set2,
    .set_parent_configure = pos_set1,
};

static void toplevel_res_destroy(struct wl_resource *res)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    if (s) {
        s->xdg_toplevel = NULL;
        s->initial_configure_sent = false;
        s->mapped = false;
    }
}

static void toplevel_set_parent(struct wl_client *c, struct wl_resource *r, struct wl_resource *parent_res)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s)
        s->parent_toplevel = parent_res ? wl_resource_get_user_data(parent_res) : NULL;
}

static void toplevel_set_title(struct wl_client *c, struct wl_resource *r, const char *title)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s)
        snprintf(s->title, sizeof(s->title), "%s", title ? title : "");
}

static void toplevel_set_app_id(struct wl_client *c, struct wl_resource *r, const char *app_id)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s)
        snprintf(s->app_id, sizeof(s->app_id), "%s", app_id ? app_id : "");
}

static void toplevel_menu(struct wl_client *c, struct wl_resource *r, struct wl_resource *seat, uint32_t ser, int32_t x, int32_t y)
{
    (void)c; (void)r; (void)seat; (void)ser; (void)x; (void)y;
}
static void toplevel_move(struct wl_client *c, struct wl_resource *r, struct wl_resource *seat, uint32_t ser)
{
    (void)c; (void)r; (void)seat; (void)ser;
}
static void toplevel_resize(struct wl_client *c, struct wl_resource *r, struct wl_resource *seat, uint32_t ser, uint32_t edges)
{
    (void)c; (void)r; (void)seat; (void)ser; (void)edges;
}

static void toplevel_set_maximized(struct wl_client *c, struct wl_resource *r)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s) {
        s->maximized = true;
        send_toplevel_configure(s, G.logical_w, G.logical_h);
    }
}

static void toplevel_unset_maximized(struct wl_client *c, struct wl_resource *r)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s) {
        s->maximized = false;
        send_toplevel_configure(s, 0, 0);
    }
}

static void toplevel_set_fullscreen(struct wl_client *c, struct wl_resource *r, struct wl_resource *out)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c; (void)out;
    if (s) {
        s->fullscreen = true;
        send_toplevel_configure(s, G.logical_w, G.logical_h);
    }
}

static void toplevel_unset_fullscreen(struct wl_client *c, struct wl_resource *r)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s) {
        s->fullscreen = false;
        send_toplevel_configure(s, s->maximized ? G.logical_w : 0, s->maximized ? G.logical_h : 0);
    }
}

static void toplevel_set_minimized(struct wl_client *c, struct wl_resource *r)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s)
        s->minimized = true;
}

static const struct xdg_toplevel_interface toplevel_impl = {
    .destroy = noop_destroy,
    .set_parent = toplevel_set_parent,
    .set_title = toplevel_set_title,
    .set_app_id = toplevel_set_app_id,
    .show_window_menu = toplevel_menu,
    .move = toplevel_move,
    .resize = toplevel_resize,
    .set_max_size = pos_set2,
    .set_min_size = pos_set2,
    .set_maximized = toplevel_set_maximized,
    .unset_maximized = toplevel_unset_maximized,
    .set_fullscreen = toplevel_set_fullscreen,
    .unset_fullscreen = toplevel_unset_fullscreen,
    .set_minimized = toplevel_set_minimized,
};

static void popup_grab(struct wl_client *c, struct wl_resource *r, struct wl_resource *seat, uint32_t ser)
{
    (void)c; (void)r; (void)seat; (void)ser;
}
static void popup_reposition(struct wl_client *c, struct wl_resource *r, struct wl_resource *pos, uint32_t tok)
{
    (void)c; (void)r; (void)pos; (void)tok;
}

static const struct xdg_popup_interface popup_impl = {
    .destroy = noop_destroy,
    .grab = popup_grab,
    .reposition = popup_reposition,
};

static void xdg_surface_res_destroy(struct wl_resource *res)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    if (s) {
        s->xdg_surface = NULL;
        s->initial_configure_sent = false;
    }
}

static void xdg_surface_get_toplevel(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    struct wl_resource *tl = wl_resource_create(client, &xdg_toplevel_interface, wl_resource_get_version(res), id);
    s->xdg_toplevel = tl;
    s->initial_configure_sent = false;
    wl_resource_set_implementation(tl, &toplevel_impl, s, toplevel_res_destroy);
}

static void xdg_surface_get_popup(struct wl_client *client, struct wl_resource *res,
                                  uint32_t id, struct wl_resource *parent, struct wl_resource *pos)
{
    (void)parent; (void)pos;
    struct wl_resource *pop = wl_resource_create(client, &xdg_popup_interface, wl_resource_get_version(res), id);
    wl_resource_set_implementation(pop, &popup_impl, NULL, NULL);
    xdg_surface_send_configure(res, wl_display_next_serial(G.display));
}

static void xdg_surface_set_geom(struct wl_client *c, struct wl_resource *r, int32_t x, int32_t y, int32_t w, int32_t h)
{
    struct comp_surface *s = wl_resource_get_user_data(r);
    (void)c;
    if (s) {
        s->geom_x = x;
        s->geom_y = y;
        s->geom_w = w;
        s->geom_h = h;
    }
}

static void xdg_surface_ack(struct wl_client *c, struct wl_resource *r, uint32_t ser)
{
    (void)c; (void)r; (void)ser;
}

static const struct xdg_surface_interface xdg_surface_impl = {
    .destroy = noop_destroy,
    .get_toplevel = xdg_surface_get_toplevel,
    .get_popup = xdg_surface_get_popup,
    .set_window_geometry = xdg_surface_set_geom,
    .ack_configure = xdg_surface_ack,
};

static void wm_create_positioner(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct wl_resource *p = wl_resource_create(client, &xdg_positioner_interface, wl_resource_get_version(res), id);
    wl_resource_set_implementation(p, &positioner_impl, NULL, NULL);
}

static void wm_get_xdg_surface(struct wl_client *client, struct wl_resource *res, uint32_t id, struct wl_resource *surf_res)
{
    struct comp_surface *s = wl_resource_get_user_data(surf_res);
    struct wl_resource *xs = wl_resource_create(client, &xdg_surface_interface, wl_resource_get_version(res), id);
    s->xdg_surface = xs;
    wl_resource_set_implementation(xs, &xdg_surface_impl, s, xdg_surface_res_destroy);
}

static const struct xdg_wm_base_interface wm_base_impl = {
    .destroy = noop_destroy,
    .create_positioner = wm_create_positioner,
    .get_xdg_surface = wm_get_xdg_surface,
    .pong = pos_set1,
};

static void bind_wm_base(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data;
    uint32_t v = version < 5 ? version : 5;
    struct wl_resource *r = wl_resource_create(client, &xdg_wm_base_interface, v, id);
    wl_resource_set_implementation(r, &wm_base_impl, NULL, NULL);
}

/* ---------------- zxdg_exporter_v2 & xdg_activation_v1 ---------------- */

static void exported_res_destroy(struct wl_resource *res)
{
    struct comp_surface *s = wl_resource_get_user_data(res);
    if (s && s->zxdg_exported == res)
        s->zxdg_exported = NULL;
}

static const struct zxdg_exported_v2_interface exported_impl = {
    .destroy = noop_destroy,
};

static void exporter_export_toplevel(struct wl_client *client, struct wl_resource *res,
                                     uint32_t id, struct wl_resource *surf_res)
{
    struct comp_surface *s = wl_resource_get_user_data(surf_res);
    struct wl_resource *ex = wl_resource_create(client, &zxdg_exported_v2_interface, wl_resource_get_version(res), id);
    wl_resource_set_implementation(ex, &exported_impl, s, exported_res_destroy);
    if (s) {
        s->zxdg_exported = ex;
        snprintf(s->exported_handle, sizeof(s->exported_handle), "offix_wl_handle_%u", ++G.next_export_id);
        zxdg_exported_v2_send_handle(ex, s->exported_handle);
    }
}

static const struct zxdg_exporter_v2_interface exporter_impl = {
    .destroy = noop_destroy,
    .export_toplevel = exporter_export_toplevel,
};

static void bind_exporter(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data; (void)version;
    struct wl_resource *r = wl_resource_create(client, &zxdg_exporter_v2_interface, 1, id);
    wl_resource_set_implementation(r, &exporter_impl, NULL, NULL);
}

static void act_tok_set_serial(struct wl_client *c, struct wl_resource *r, uint32_t ser, struct wl_resource *seat)
{
    (void)c; (void)r; (void)ser; (void)seat;
}
static void act_tok_set_app_id(struct wl_client *c, struct wl_resource *r, const char *app_id)
{
    (void)c; (void)r; (void)app_id;
}
static void act_tok_set_surface(struct wl_client *c, struct wl_resource *r, struct wl_resource *surf)
{
    (void)c; (void)r; (void)surf;
}
static void act_tok_commit(struct wl_client *c, struct wl_resource *r)
{
    char tok[64];
    (void)c;
    snprintf(tok, sizeof(tok), "offix_act_token_%u", ++G.next_token_id);
    xdg_activation_token_v1_send_done(r, tok);
}

static const struct xdg_activation_token_v1_interface act_token_impl = {
    .set_serial = act_tok_set_serial,
    .set_app_id = act_tok_set_app_id,
    .set_surface = act_tok_set_surface,
    .commit = act_tok_commit,
    .destroy = noop_destroy,
};

static void act_get_token(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct wl_resource *t = wl_resource_create(client, &xdg_activation_token_v1_interface, wl_resource_get_version(res), id);
    wl_resource_set_implementation(t, &act_token_impl, NULL, NULL);
}

static void act_activate(struct wl_client *c, struct wl_resource *r, const char *token, struct wl_resource *surf_res)
{
    struct comp_surface *s = wl_resource_get_user_data(surf_res);
    (void)c; (void)r;
    if (s) {
        snprintf(s->activated_token, sizeof(s->activated_token), "%s", token ? token : "");
        focus_surface(s);
    }
}

static const struct xdg_activation_v1_interface activation_impl = {
    .destroy = noop_destroy,
    .get_activation_token = act_get_token,
    .activate = act_activate,
};

static void bind_activation(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data; (void)version;
    struct wl_resource *r = wl_resource_create(client, &xdg_activation_v1_interface, 1, id);
    wl_resource_set_implementation(r, &activation_impl, NULL, NULL);
}

/* ---------------- wl_seat (pointer + keyboard) ---------------- */

static void ptr_res_destroy(struct wl_resource *res)
{
    struct client_seat_res *cs = wl_resource_get_user_data(res);
    if (cs && cs->pointer == res)
        cs->pointer = NULL;
}

static void ptr_set_cursor(struct wl_client *c, struct wl_resource *r, uint32_t ser,
                           struct wl_resource *surf, int32_t hx, int32_t hy)
{
    (void)c; (void)r; (void)ser; (void)surf; (void)hx; (void)hy;
}

static const struct wl_pointer_interface pointer_impl = {
    .set_cursor = ptr_set_cursor,
    .release = noop_destroy,
};

static void kbd_res_destroy(struct wl_resource *res)
{
    struct client_seat_res *cs = wl_resource_get_user_data(res);
    if (cs && cs->keyboard == res)
        cs->keyboard = NULL;
}

static const struct wl_keyboard_interface keyboard_impl = {
    .release = noop_destroy,
};

static void send_keymap(struct wl_resource *kbd)
{
    int fd = memfd_create("offix-keymap", MFD_CLOEXEC);
    if (fd < 0)
        return;
    if (write(fd, G.keymap_str, G.keymap_size) == (ssize_t)G.keymap_size) {
        lseek(fd, 0, SEEK_SET);
        wl_keyboard_send_keymap(kbd, WL_KEYBOARD_KEYMAP_FORMAT_XKB_V1, fd, (uint32_t)G.keymap_size);
    }
    close(fd);
    if (wl_resource_get_version(kbd) >= 4)
        wl_keyboard_send_repeat_info(kbd, 25, 600);
}

static void seat_get_pointer(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct client_seat_res *cs = get_client_seat(client, true);
    struct wl_resource *p = wl_resource_create(client, &wl_pointer_interface, wl_resource_get_version(res), id);
    cs->pointer = p;
    wl_resource_set_implementation(p, &pointer_impl, cs, ptr_res_destroy);
}

static void seat_get_keyboard(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct client_seat_res *cs = get_client_seat(client, true);
    struct wl_resource *k = wl_resource_create(client, &wl_keyboard_interface, wl_resource_get_version(res), id);
    cs->keyboard = k;
    wl_resource_set_implementation(k, &keyboard_impl, cs, kbd_res_destroy);
    send_keymap(k);
    if (G.kb_focus && G.kb_focus->client == client && G.kb_focus->wl_surface) {
        struct wl_array keys;
        wl_array_init(&keys);
        wl_keyboard_send_enter(k, wl_display_next_serial(G.display), G.kb_focus->wl_surface, &keys);
        wl_array_release(&keys);
        wl_keyboard_send_modifiers(k, wl_display_next_serial(G.display), 0, 0, 0, 0);
    }
}

static void seat_get_touch(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    (void)client; (void)res; (void)id;
}

static const struct wl_seat_interface seat_impl = {
    .get_pointer = seat_get_pointer,
    .get_keyboard = seat_get_keyboard,
    .get_touch = seat_get_touch,
    .release = noop_destroy,
};

static void bind_seat(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data;
    uint32_t v = version < 8 ? version : 8;
    struct wl_resource *r = wl_resource_create(client, &wl_seat_interface, v, id);
    get_client_seat(client, true);
    wl_resource_set_implementation(r, &seat_impl, NULL, NULL);
    wl_seat_send_capabilities(r, WL_SEAT_CAPABILITY_POINTER | WL_SEAT_CAPABILITY_KEYBOARD);
    if (v >= 2)
        wl_seat_send_name(r, "seat0");
}

/* ---------------- zwp_text_input_manager_v3 ---------------- */

static void ti_res_destroy(struct wl_resource *res)
{
    struct client_seat_res *cs = wl_resource_get_user_data(res);
    if (cs && cs->text_input == res)
        cs->text_input = NULL;
}

static void ti_enable(struct wl_client *c, struct wl_resource *r)
{
    struct client_seat_res *cs = wl_resource_get_user_data(r);
    (void)c;
    if (cs)
        cs->pending_ime_enabled = true;
}

static void ti_disable(struct wl_client *c, struct wl_resource *r)
{
    struct client_seat_res *cs = wl_resource_get_user_data(r);
    (void)c;
    if (cs)
        cs->pending_ime_enabled = false;
}

static void ti_surrounding(struct wl_client *c, struct wl_resource *r, const char *t, int32_t cur, int32_t anc)
{
    (void)c; (void)r; (void)t; (void)cur; (void)anc;
}
static void ti_cause(struct wl_client *c, struct wl_resource *r, uint32_t cause)
{
    (void)c; (void)r; (void)cause;
}
static void ti_content_type(struct wl_client *c, struct wl_resource *r, uint32_t hint, uint32_t purpose)
{
    (void)c; (void)r; (void)hint; (void)purpose;
}

static void ti_cursor_rect(struct wl_client *c, struct wl_resource *r, int32_t x, int32_t y, int32_t w, int32_t h)
{
    struct client_seat_res *cs = wl_resource_get_user_data(r);
    (void)c;
    if (cs) {
        cs->pending_ime_x = x;
        cs->pending_ime_y = y;
        cs->pending_ime_w = w;
        cs->pending_ime_h = h;
    }
}

static void ti_commit(struct wl_client *c, struct wl_resource *r)
{
    struct client_seat_res *cs = wl_resource_get_user_data(r);
    (void)c;
    if (cs) {
        cs->ime_enabled = cs->pending_ime_enabled;
        cs->ime_x = cs->pending_ime_x;
        cs->ime_y = cs->pending_ime_y;
        cs->ime_w = cs->pending_ime_w;
        cs->ime_h = cs->pending_ime_h;
        cs->ime_commit_serial++;
        zwp_text_input_v3_send_done(r, cs->ime_commit_serial);
    }
}

static const struct zwp_text_input_v3_interface text_input_impl = {
    .destroy = noop_destroy,
    .enable = ti_enable,
    .disable = ti_disable,
    .set_surrounding_text = ti_surrounding,
    .set_text_change_cause = ti_cause,
    .set_content_type = ti_content_type,
    .set_cursor_rectangle = ti_cursor_rect,
    .commit = ti_commit,
};

static void ti_mgr_get(struct wl_client *client, struct wl_resource *res, uint32_t id, struct wl_resource *seat)
{
    (void)seat;
    struct client_seat_res *cs = get_client_seat(client, true);
    struct wl_resource *ti = wl_resource_create(client, &zwp_text_input_v3_interface, wl_resource_get_version(res), id);
    cs->text_input = ti;
    wl_resource_set_implementation(ti, &text_input_impl, cs, ti_res_destroy);
    if (G.kb_focus && G.kb_focus->client == client && G.kb_focus->wl_surface)
        zwp_text_input_v3_send_enter(ti, G.kb_focus->wl_surface);
}

static const struct zwp_text_input_manager_v3_interface ti_mgr_impl = {
    .destroy = noop_destroy,
    .get_text_input = ti_mgr_get,
};

static void bind_ti_mgr(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data; (void)version;
    struct wl_resource *r = wl_resource_create(client, &zwp_text_input_manager_v3_interface, 1, id);
    wl_resource_set_implementation(r, &ti_mgr_impl, NULL, NULL);
}

/* ---------------- wl_data_device_manager (clipboard) ---------------- */

static void ds_res_destroy(struct wl_resource *res)
{
    struct comp_data_source *ds = wl_resource_get_user_data(res);
    if (!ds)
        return;
    if (G.selection_client_source == ds)
        G.selection_client_source = NULL;
    wl_list_remove(&ds->link);
    for (int i = 0; i < ds->mime_count; i++)
        free(ds->mimes[i]);
    free(ds);
}

static void ds_offer(struct wl_client *c, struct wl_resource *r, const char *mime)
{
    struct comp_data_source *ds = wl_resource_get_user_data(r);
    (void)c;
    if (ds && mime && ds->mime_count < 32)
        ds->mimes[ds->mime_count++] = strdup(mime);
}

static void ds_set_actions(struct wl_client *c, struct wl_resource *r, uint32_t actions)
{
    (void)c; (void)r; (void)actions;
}

static const struct wl_data_source_interface data_source_impl = {
    .offer = ds_offer,
    .destroy = noop_destroy,
    .set_actions = ds_set_actions,
};

static void offer_accept(struct wl_client *c, struct wl_resource *r, uint32_t ser, const char *mime)
{
    (void)c; (void)r; (void)ser; (void)mime;
}

static void offer_receive(struct wl_client *c, struct wl_resource *r, const char *mime, int32_t fd)
{
    (void)c; (void)r; (void)mime;
    if (G.host_clip_text && G.host_clip_len > 0) {
        size_t off = 0;
        while (off < G.host_clip_len) {
            ssize_t n = write(fd, G.host_clip_text + off, G.host_clip_len - off);
            if (n <= 0)
                break;
            off += (size_t)n;
        }
    }
    close(fd);
}

static void offer_finish(struct wl_client *c, struct wl_resource *r)
{
    (void)c; (void)r;
}
static void offer_set_actions(struct wl_client *c, struct wl_resource *r, uint32_t a, uint32_t p)
{
    (void)c; (void)r; (void)a; (void)p;
}

static const struct wl_data_offer_interface data_offer_impl = {
    .accept = offer_accept,
    .receive = offer_receive,
    .destroy = noop_destroy,
    .finish = offer_finish,
    .set_actions = offer_set_actions,
};

static void dd_res_destroy(struct wl_resource *res)
{
    struct client_seat_res *cs = wl_resource_get_user_data(res);
    if (cs && cs->data_device == res)
        cs->data_device = NULL;
}

static void dd_start_drag(struct wl_client *c, struct wl_resource *r, struct wl_resource *src,
                          struct wl_resource *orig, struct wl_resource *icon, uint32_t ser)
{
    (void)c; (void)r; (void)src; (void)orig; (void)icon; (void)ser;
}

static void dd_set_selection(struct wl_client *c, struct wl_resource *r, struct wl_resource *src_res, uint32_t ser)
{
    (void)c; (void)r; (void)ser;
    G.selection_client_source = src_res ? wl_resource_get_user_data(src_res) : NULL;
}

static const struct wl_data_device_interface data_device_impl = {
    .start_drag = dd_start_drag,
    .set_selection = dd_set_selection,
    .release = noop_destroy,
};

static void ddm_create_source(struct wl_client *client, struct wl_resource *res, uint32_t id)
{
    struct comp_data_source *ds = calloc(1, sizeof(*ds));
    ds->resource = wl_resource_create(client, &wl_data_source_interface, wl_resource_get_version(res), id);
    wl_resource_set_implementation(ds->resource, &data_source_impl, ds, ds_res_destroy);
    wl_list_insert(G.data_sources.prev, &ds->link);
}

static void push_host_clip_to_device(struct wl_client *client, struct wl_resource *dd)
{
    struct wl_resource *offer;
    if (!dd || !G.host_clip_text)
        return;
    offer = wl_resource_create(client, &wl_data_offer_interface, wl_resource_get_version(dd), 0);
    wl_resource_set_implementation(offer, &data_offer_impl, NULL, NULL);
    wl_data_device_send_data_offer(dd, offer);
    wl_data_offer_send_offer(offer, "text/plain;charset=utf-8");
    wl_data_offer_send_offer(offer, "text/plain");
    wl_data_device_send_selection(dd, offer);
}

static void ddm_get_device(struct wl_client *client, struct wl_resource *res, uint32_t id, struct wl_resource *seat)
{
    (void)seat;
    struct client_seat_res *cs = get_client_seat(client, true);
    struct wl_resource *dd = wl_resource_create(client, &wl_data_device_interface, wl_resource_get_version(res), id);
    cs->data_device = dd;
    wl_resource_set_implementation(dd, &data_device_impl, cs, dd_res_destroy);
    if (G.host_clip_text)
        push_host_clip_to_device(client, dd);
}

static const struct wl_data_device_manager_interface ddm_impl = {
    .create_data_source = ddm_create_source,
    .get_data_device = ddm_get_device,
};

static void bind_ddm(struct wl_client *client, void *data, uint32_t version, uint32_t id)
{
    (void)data;
    uint32_t v = version < 3 ? version : 3;
    struct wl_resource *r = wl_resource_create(client, &wl_data_device_manager_interface, v, id);
    wl_resource_set_implementation(r, &ddm_impl, NULL, NULL);
}

/* ---------------- Compositing & Screenshot ---------------- */

static void blit_surface(uint32_t *fb, int fb_w, int fb_h,
                         const struct comp_surface *s, int dst_x_log, int dst_y_log)
{
    if (!s->mapped || !s->pixels || s->buf_w <= 0 || s->buf_h <= 0)
        return;

    double src_x = s->vp_src_w > 0 ? s->vp_src_x : 0.0;
    double src_y = s->vp_src_h > 0 ? s->vp_src_y : 0.0;
    double src_w = s->vp_src_w > 0 ? s->vp_src_w : (double)s->buf_w;
    double src_h = s->vp_src_h > 0 ? s->vp_src_h : (double)s->buf_h;

    int dst_w_phys = s->vp_dst_w > 0 ? (int)lround(s->vp_dst_w * G.scale) : s->buf_w;
    int dst_h_phys = s->vp_dst_h > 0 ? (int)lround(s->vp_dst_h * G.scale) : s->buf_h;
    int dst_x_phys = (int)lround(dst_x_log * G.scale);
    int dst_y_phys = (int)lround(dst_y_log * G.scale);

    if (dst_w_phys <= 0 || dst_h_phys <= 0)
        return;

    for (int py = 0; py < dst_h_phys; py++) {
        int fy = dst_y_phys + py;
        if (fy < 0 || fy >= fb_h)
            continue;
        int sy = (int)(src_y + (py + 0.5) * src_h / dst_h_phys);
        if (sy < 0) sy = 0;
        if (sy >= s->buf_h) sy = s->buf_h - 1;

        for (int px = 0; px < dst_w_phys; px++) {
            int fx = dst_x_phys + px;
            if (fx < 0 || fx >= fb_w)
                continue;
            int sx = (int)(src_x + (px + 0.5) * src_w / dst_w_phys);
            if (sx < 0) sx = 0;
            if (sx >= s->buf_w) sx = s->buf_w - 1;

            uint32_t sp = s->pixels[(size_t)sy * (size_t)s->buf_w + (size_t)sx];
            uint32_t sa = (sp >> 24) & 0xff;
            if (sa == 255) {
                fb[(size_t)fy * (size_t)fb_w + (size_t)fx] = sp;
            } else if (sa > 0) {
                uint32_t dp = fb[(size_t)fy * (size_t)fb_w + (size_t)fx];
                uint32_t inv = 255 - sa;
                uint32_t r = ((sp >> 16) & 0xff) + (((dp >> 16) & 0xff) * inv) / 255;
                uint32_t g = ((sp >> 8) & 0xff) + (((dp >> 8) & 0xff) * inv) / 255;
                uint32_t b = (sp & 0xff) + ((dp & 0xff) * inv) / 255;
                if (r > 255) r = 255;
                if (g > 255) g = 255;
                if (b > 255) b = 255;
                fb[(size_t)fy * (size_t)fb_w + (size_t)fx] = 0xff000000u | (r << 16) | (g << 8) | b;
            }
        }
    }
}

static void blit_subsurfaces(uint32_t *fb, int w, int h,
                             const struct comp_surface *parent,
                             int px, int py, int depth)
{
    struct comp_surface *sub;
    if (depth >= 8)
        return;
    wl_list_for_each(sub, &G.surfaces, link) {
        if (sub->wl_subsurface && sub->sub_parent == parent && sub->mapped) {
            int sx = px + sub->sub_x;
            int sy = py + sub->sub_y;
            blit_surface(fb, w, h, sub, sx, sy);
            blit_subsurfaces(fb, w, h, sub, sx, sy, depth + 1);
        }
    }
}

static bool write_screenshot_ppm(const char *path)
{
    int w = G.phys_w, h = G.phys_h;
    uint32_t *fb = malloc((size_t)w * (size_t)h * 4);
    if (!fb)
        return false;

    for (int i = 0; i < w * h; i++)
        fb[i] = 0xff2c3e50u;

    struct comp_surface *tl;
    wl_list_for_each(tl, &G.surfaces, link) {
        if (!tl->xdg_toplevel || !tl->mapped || tl->minimized)
            continue;
        int tx = 0, ty = 0;
        if (!tl->maximized && !tl->fullscreen) {
            int tw = tl->vp_dst_w > 0 ? tl->vp_dst_w : (int)lround(tl->buf_w / G.scale);
            int th = tl->vp_dst_h > 0 ? tl->vp_dst_h : (int)lround(tl->buf_h / G.scale);
            if (tw < G.logical_w) tx = (G.logical_w - tw) / 2;
            if (th < G.logical_h) ty = (G.logical_h - th) / 2;
        }
        blit_surface(fb, w, h, tl, tx, ty);
        blit_subsurfaces(fb, w, h, tl, tx, ty, 0);
    }

    FILE *fp = fopen(path, "wb");
    if (!fp) {
        free(fb);
        return false;
    }
    fprintf(fp, "P6\n%d %d\n255\n", w, h);
    uint8_t *row = malloc((size_t)w * 3);
    for (int y = 0; y < h; y++) {
        for (int x = 0; x < w; x++) {
            uint32_t p = fb[(size_t)y * (size_t)w + (size_t)x];
            row[x * 3 + 0] = (p >> 16) & 0xff;
            row[x * 3 + 1] = (p >> 8) & 0xff;
            row[x * 3 + 2] = p & 0xff;
        }
        fwrite(row, 1, (size_t)w * 3, fp);
    }
    free(row);
    fclose(fp);
    free(fb);
    return true;
}

/* ---------------- Control socket ---------------- */

static void fprint_json_str(FILE *fp, const char *s)
{
    fputc('"', fp);
    for (const unsigned char *p = (const unsigned char *)(s ? s : ""); *p; p++) {
        if (*p == '"') fputs("\\\"", fp);
        else if (*p == '\\') fputs("\\\\", fp);
        else if (*p == '\n') fputs("\\n", fp);
        else if (*p == '\r') fputs("\\r", fp);
        else if (*p == '\t') fputs("\\t", fp);
        else if (*p < 0x20) fprintf(fp, "\\u%04x", *p);
        else fputc(*p, fp);
    }
    fputc('"', fp);
}

static void handle_ctrl_command(int cfd, char *line)
{
    size_t len = strlen(line);
    while (len > 0 && (line[len - 1] == '\n' || line[len - 1] == '\r'))
        line[--len] = '\0';

    FILE *out = fdopen(cfd, "w");
    if (!out) {
        close(cfd);
        return;
    }

    if (strcmp(line, "LIST") == 0) {
        struct comp_surface *s;
        bool first = true;
        fputc('[', out);
        wl_list_for_each(s, &G.surfaces, link) {
            if (!s->xdg_toplevel && !s->wl_subsurface)
                continue;
            struct client_seat_res *cs = get_client_seat(s->client, false);
            if (!first) fputc(',', out);
            first = false;
            fprintf(out, "{\"id\":%u,\"role\":\"%s\",\"mapped\":%s,\"maximized\":%s,",
                    s->id,
                    s->xdg_toplevel ? "toplevel" : "subsurface",
                    s->mapped ? "true" : "false",
                    s->maximized ? "true" : "false");
            fputs("\"title\":", out); fprint_json_str(out, s->title);
            fputs(",\"app_id\":", out); fprint_json_str(out, s->app_id);
            fputs(",\"exported_handle\":", out); fprint_json_str(out, s->exported_handle);
            fputs(",\"activated_token\":", out); fprint_json_str(out, s->activated_token);
            fprintf(out, ",\"parent_id\":%u,\"owner_id\":%u,\"sub_x\":%d,\"sub_y\":%d,"
                         "\"geom_w\":%d,\"geom_h\":%d,\"dst_w\":%d,\"dst_h\":%d,"
                         "\"buf_w\":%d,\"buf_h\":%d,\"focused\":%s,\"ime_enabled\":%s,"
                         "\"ime_rect\":[%d,%d,%d,%d]}",
                    s->parent_toplevel ? s->parent_toplevel->id : 0,
                    s->sub_parent ? s->sub_parent->id : 0,
                    s->sub_x, s->sub_y,
                    s->geom_w, s->geom_h, s->vp_dst_w, s->vp_dst_h,
                    s->buf_w, s->buf_h,
                    (G.kb_focus == s) ? "true" : "false",
                    (cs && cs->ime_enabled) ? "true" : "false",
                    cs ? cs->ime_x : 0, cs ? cs->ime_y : 0,
                    cs ? cs->ime_w : 0, cs ? cs->ime_h : 0);
        }
        fputs("]\n", out);
    } else if (strncmp(line, "SCREENSHOT ", 11) == 0) {
        bool ok = write_screenshot_ppm(line + 11);
        fprintf(out, "{\"ok\":%s}\n", ok ? "true" : "false");
    } else if (strncmp(line, "FOCUS ", 6) == 0) {
        uint32_t id = (uint32_t)strtoul(line + 6, NULL, 10);
        struct comp_surface *s = find_surface_by_id(id);
        if (s) focus_surface(s);
        fprintf(out, "{\"ok\":%s}\n", s ? "true" : "false");
    } else if (strncmp(line, "CLICK ", 6) == 0 || strncmp(line, "MOVE ", 5) == 0) {
        bool do_click = (line[0] == 'C');
        uint32_t id = 0, btn = BTN_LEFT;
        double sx = 0, sy = 0;
        int n = sscanf(line + (do_click ? 6 : 5), "%u %lf %lf %u", &id, &sx, &sy, &btn);
        struct comp_surface *s = (n >= 3) ? find_surface_by_id(id) : NULL;
        struct client_seat_res *cs = s ? get_client_seat(s->client, false) : NULL;
        if (s && cs && cs->pointer && s->wl_surface) {
            if (do_click && s->xdg_toplevel)
                focus_surface(s);
            if (G.ptr_focus != s) {
                if (G.ptr_focus && G.ptr_focus->wl_surface) {
                    struct client_seat_res *pcs = get_client_seat(G.ptr_focus->client, false);
                    if (pcs && pcs->pointer) {
                        wl_pointer_send_leave(pcs->pointer, wl_display_next_serial(G.display), G.ptr_focus->wl_surface);
                        if (wl_resource_get_version(pcs->pointer) >= 5)
                            wl_pointer_send_frame(pcs->pointer);
                    }
                }
                G.ptr_focus = s;
                wl_pointer_send_enter(cs->pointer, wl_display_next_serial(G.display), s->wl_surface,
                                      wl_fixed_from_double(sx), wl_fixed_from_double(sy));
            } else {
                wl_pointer_send_motion(cs->pointer, now_ms(), wl_fixed_from_double(sx), wl_fixed_from_double(sy));
            }
            if (wl_resource_get_version(cs->pointer) >= 5)
                wl_pointer_send_frame(cs->pointer);
            if (do_click) {
                wl_pointer_send_button(cs->pointer, wl_display_next_serial(G.display), now_ms(), btn, WL_POINTER_BUTTON_STATE_PRESSED);
                if (wl_resource_get_version(cs->pointer) >= 5)
                    wl_pointer_send_frame(cs->pointer);
                wl_pointer_send_button(cs->pointer, wl_display_next_serial(G.display), now_ms(), btn, WL_POINTER_BUTTON_STATE_RELEASED);
                if (wl_resource_get_version(cs->pointer) >= 5)
                    wl_pointer_send_frame(cs->pointer);
            }
            wl_display_flush_clients(G.display);
            fprintf(out, "{\"ok\":true}\n");
        } else {
            fprintf(out, "{\"ok\":false}\n");
        }
    } else if (strncmp(line, "KEY ", 4) == 0) {
        uint32_t key = 0, st = 0;
        struct client_seat_res *cs = G.kb_focus ? get_client_seat(G.kb_focus->client, false) : NULL;
        if (sscanf(line + 4, "%u %u", &key, &st) == 2 && cs && cs->keyboard) {
            wl_keyboard_send_key(cs->keyboard, wl_display_next_serial(G.display), now_ms(), key,
                                 st ? WL_KEYBOARD_KEY_STATE_PRESSED : WL_KEYBOARD_KEY_STATE_RELEASED);
            wl_display_flush_clients(G.display);
            fprintf(out, "{\"ok\":true}\n");
        } else {
            fprintf(out, "{\"ok\":false}\n");
        }
    } else if (strncmp(line, "MODS ", 5) == 0) {
        uint32_t dep = 0, lat = 0, lck = 0, grp = 0;
        struct client_seat_res *cs = G.kb_focus ? get_client_seat(G.kb_focus->client, false) : NULL;
        if (sscanf(line + 5, "%u %u %u %u", &dep, &lat, &lck, &grp) >= 1 && cs && cs->keyboard) {
            wl_keyboard_send_modifiers(cs->keyboard, wl_display_next_serial(G.display), dep, lat, lck, grp);
            wl_display_flush_clients(G.display);
            fprintf(out, "{\"ok\":true}\n");
        } else {
            fprintf(out, "{\"ok\":false}\n");
        }
    } else if (strncmp(line, "IME_PREEDIT ", 12) == 0) {
        int32_t b = 0, e = 0;
        int off = 0;
        struct client_seat_res *cs = G.kb_focus ? get_client_seat(G.kb_focus->client, false) : NULL;
        if (sscanf(line + 12, "%d %d %n", &b, &e, &off) >= 2 && cs && cs->text_input) {
            const char *txt = line + 12 + off;
            zwp_text_input_v3_send_preedit_string(cs->text_input, txt[0] ? txt : NULL, b, e);
            zwp_text_input_v3_send_done(cs->text_input, cs->ime_commit_serial);
            wl_display_flush_clients(G.display);
            fprintf(out, "{\"ok\":true}\n");
        } else {
            fprintf(out, "{\"ok\":false}\n");
        }
    } else if (strncmp(line, "IME_COMMIT ", 11) == 0) {
        struct client_seat_res *cs = G.kb_focus ? get_client_seat(G.kb_focus->client, false) : NULL;
        if (cs && cs->text_input) {
            zwp_text_input_v3_send_commit_string(cs->text_input, line + 11);
            zwp_text_input_v3_send_done(cs->text_input, cs->ime_commit_serial);
            wl_display_flush_clients(G.display);
            fprintf(out, "{\"ok\":true}\n");
        } else {
            fprintf(out, "{\"ok\":false}\n");
        }
    } else if (strncmp(line, "MAXIMIZE ", 9) == 0) {
        uint32_t id = 0, flag = 0;
        if (sscanf(line + 9, "%u %u", &id, &flag) == 2) {
            struct comp_surface *s = find_surface_by_id(id);
            if (s && s->xdg_toplevel) {
                s->maximized = (flag != 0);
                send_toplevel_configure(s, s->maximized ? G.logical_w : 0, s->maximized ? G.logical_h : 0);
                wl_display_flush_clients(G.display);
                fprintf(out, "{\"ok\":true}\n");
            } else {
                fprintf(out, "{\"ok\":false}\n");
            }
        } else {
            fprintf(out, "{\"ok\":false}\n");
        }
    } else if (strncmp(line, "CLIP_SET ", 9) == 0) {
        free(G.host_clip_text);
        G.host_clip_text = strdup(line + 9);
        G.host_clip_len = strlen(G.host_clip_text);
        struct client_seat_res *cs;
        wl_list_for_each(cs, &G.client_seats, link) {
            if (cs->data_device)
                push_host_clip_to_device(cs->client, cs->data_device);
        }
        wl_display_flush_clients(G.display);
        fprintf(out, "{\"ok\":true}\n");
    } else if (strncmp(line, "CLIP_GET ", 9) == 0) {
        const char *mime = line + 9;
        int pfd[2];
        if (G.selection_client_source && G.selection_client_source->resource && pipe2(pfd, O_CLOEXEC | O_NONBLOCK) == 0) {
            wl_data_source_send_send(G.selection_client_source->resource, mime, pfd[1]);
            close(pfd[1]);
            wl_display_flush_clients(G.display);

            char buf[65536];
            size_t total = 0;
            uint32_t start = now_ms();
            while (now_ms() - start < 2000 && total < sizeof(buf) - 1) {
                wl_event_loop_dispatch(G.loop, 10);
                wl_display_flush_clients(G.display);
                ssize_t n = read(pfd[0], buf + total, sizeof(buf) - 1 - total);
                if (n > 0) {
                    total += (size_t)n;
                } else if (n == 0) {
                    break;
                } else if (errno != EAGAIN && errno != EINTR) {
                    break;
                }
            }
            close(pfd[0]);
            buf[total] = '\0';
            fputs("{\"ok\":true,\"mimes\":[", out);
            for (int i = 0; i < G.selection_client_source->mime_count; i++) {
                if (i) fputc(',', out);
                fprint_json_str(out, G.selection_client_source->mimes[i]);
            }
            fputs("],\"data\":", out);
            fprint_json_str(out, buf);
            fputs("}\n", out);
        } else {
            fprintf(out, "{\"ok\":false,\"reason\":\"no_client_selection\"}\n");
        }
    } else {
        fprintf(out, "{\"ok\":false,\"error\":\"unknown_cmd\"}\n");
    }

    fflush(out);
    fclose(out);
    wl_display_flush_clients(G.display);
}

static int on_ctrl_accept(int fd, uint32_t mask, void *data)
{
    (void)mask; (void)data;
    int cfd = accept4(fd, NULL, NULL, SOCK_CLOEXEC);
    if (cfd < 0)
        return 0;
    char buf[8192];
    size_t used = 0;
    while (used < sizeof(buf) - 1) {
        ssize_t n = read(cfd, buf + used, sizeof(buf) - 1 - used);
        if (n <= 0)
            break;
        used += (size_t)n;
        if (memchr(buf, '\n', used))
            break;
    }
    buf[used] = '\0';
    handle_ctrl_command(cfd, buf);
    return 0;
}

static int on_sigterm(int sig, void *data)
{
    (void)sig; (void)data;
    wl_display_terminate(G.display);
    return 0;
}

int main(int argc, char **argv)
{
    const char *socket_path = NULL;
    const char *ctrl_path = NULL;
    G.phys_w = 1280;
    G.phys_h = 1024;
    G.scale = 1.0;

    for (int i = 1; i < argc; i++) {
        if (!strcmp(argv[i], "--socket") && i + 1 < argc) socket_path = argv[++i];
        else if (!strcmp(argv[i], "--control") && i + 1 < argc) ctrl_path = argv[++i];
        else if (!strcmp(argv[i], "--width") && i + 1 < argc) G.phys_w = atoi(argv[++i]);
        else if (!strcmp(argv[i], "--height") && i + 1 < argc) G.phys_h = atoi(argv[++i]);
        else if (!strcmp(argv[i], "--scale") && i + 1 < argc) G.scale = atof(argv[++i]);
    }
    if (!socket_path || !ctrl_path || G.phys_w <= 0 || G.phys_h <= 0 || G.scale <= 0.0) {
        fprintf(stderr, "Usage: %s --socket /path/to/wayland-sock --control /path/to/ctrl-sock [--width W] [--height H] [--scale S]\n", argv[0]);
        return 2;
    }

    G.logical_w = (int)lround(G.phys_w / G.scale);
    G.logical_h = (int)lround(G.phys_h / G.scale);

    wl_list_init(&G.surfaces);
    wl_list_init(&G.client_seats);
    wl_list_init(&G.data_sources);

    struct xkb_context *xkb_ctx = xkb_context_new(XKB_CONTEXT_NO_FLAGS);
    struct xkb_rule_names names = { .layout = "us" };
    struct xkb_keymap *keymap = xkb_keymap_new_from_names(xkb_ctx, &names, XKB_KEYMAP_COMPILE_NO_FLAGS);
    G.keymap_str = xkb_keymap_get_as_string(keymap, XKB_KEYMAP_FORMAT_TEXT_V1);
    G.keymap_size = strlen(G.keymap_str) + 1;
    xkb_keymap_unref(keymap);
    xkb_context_unref(xkb_ctx);

    G.display = wl_display_create();
    G.loop = wl_display_get_event_loop(G.display);
    wl_event_loop_add_signal(G.loop, SIGINT, on_sigterm, NULL);
    wl_event_loop_add_signal(G.loop, SIGTERM, on_sigterm, NULL);

    unlink(socket_path);
    if (wl_display_add_socket(G.display, socket_path) != 0) {
        perror("wl_display_add_socket");
        return 1;
    }

    wl_display_init_shm(G.display);
    wl_global_create(G.display, &wl_compositor_interface, 6, NULL, bind_compositor);
    wl_global_create(G.display, &wl_subcompositor_interface, 1, NULL, bind_subcompositor);
    wl_global_create(G.display, &wp_viewporter_interface, 1, NULL, bind_viewporter);
    wl_global_create(G.display, &wp_fractional_scale_manager_v1_interface, 1, NULL, bind_frac_mgr);
    wl_global_create(G.display, &wl_output_interface, 2, NULL, bind_output);
    wl_global_create(G.display, &zxdg_output_manager_v1_interface, 3, NULL, bind_xdg_out_mgr);
    wl_global_create(G.display, &xdg_wm_base_interface, 5, NULL, bind_wm_base);
    wl_global_create(G.display, &wl_seat_interface, 8, NULL, bind_seat);
    wl_global_create(G.display, &zwp_text_input_manager_v3_interface, 1, NULL, bind_ti_mgr);
    wl_global_create(G.display, &wl_data_device_manager_interface, 3, NULL, bind_ddm);
    wl_global_create(G.display, &zxdg_exporter_v2_interface, 1, NULL, bind_exporter);
    wl_global_create(G.display, &xdg_activation_v1_interface, 1, NULL, bind_activation);

    unlink(ctrl_path);
    G.ctrl_fd = socket(AF_UNIX, SOCK_STREAM | SOCK_CLOEXEC, 0);
    struct sockaddr_un addr = { .sun_family = AF_UNIX };
    snprintf(addr.sun_path, sizeof(addr.sun_path), "%s", ctrl_path);
    if (bind(G.ctrl_fd, (struct sockaddr *)&addr, sizeof(addr)) != 0 || listen(G.ctrl_fd, 16) != 0) {
        perror("bind control socket");
        return 1;
    }
    wl_event_loop_add_fd(G.loop, G.ctrl_fd, WL_EVENT_READABLE, on_ctrl_accept, NULL);

    wl_display_run(G.display);

    close(G.ctrl_fd);
    unlink(ctrl_path);
    unlink(socket_path);
    wl_display_destroy(G.display);
    free(G.keymap_str);
    free(G.host_clip_text);
    return 0;
}
