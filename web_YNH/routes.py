
from flask import Blueprint, render_template

web_ynh_bp = Blueprint(
    "web_ynh",
    __name__,
    template_folder="templates",
    static_folder="static",
    static_url_path="/web-ynh-static"
)


@web_ynh_bp.route("/")
def home():
    return render_template("index.html")


@web_ynh_bp.route("/tentang")
def tentang():
    return render_template("tentang.html")


@web_ynh_bp.route("/layanan")
def layanan():
    return render_template("layanan.html")


@web_ynh_bp.route("/berita")
def berita():
    return render_template("berita.html")


@web_ynh_bp.route("/kontak")
def kontak():
    return render_template("kontak.html")


@web_ynh_bp.route("/collection")
def collection():
    return render_template("collection.html")


@web_ynh_bp.route("/why-us")
def why_us():
    return render_template("why_us.html")


@web_ynh_bp.route("/owner")
def owner():
    return render_template("owner.html")
