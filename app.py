
from flask import Flask, g, send_from_directory
import os
import sys
from dotenv import load_dotenv

from database import close_db, init_connection_pool
from Modules.module_1_auth import JWT_SECRET

load_dotenv(
    dotenv_path=os.path.join(os.path.dirname(__file__), ".env"),
    override=True
)

sys.path.append(os.path.abspath(os.path.dirname(__file__)))


app = Flask(__name__, template_folder=os.path.abspath(os.path.dirname(__file__)))
app.config['SECRET_KEY'] = JWT_SECRET


print("Starting PayrollPro …")


def register_module_routes(module_app):
    for rule in list(module_app.url_map.iter_rules()):
        if rule.endpoint == "static":
            continue
        opts = {
            attr: getattr(rule, attr)
            for attr in ("methods", "defaults", "strict_slashes")
            if getattr(rule, attr) is not None
        }
        view_func = module_app.view_functions[rule.endpoint]

        try:
            app.add_url_rule(rule.rule, rule.endpoint, view_func, **opts)
        except AssertionError:
            unique_endpoint = f"{view_func.__module__}_{rule.endpoint}"
            app.add_url_rule(rule.rule, unique_endpoint, view_func, **opts)

def initialize_app(app_instance):
    """Initialize database and register routes within the app context."""
    with app_instance.app_context():
        init_connection_pool()
        from Modules import (
            module_1_auth, module_2_org, module_3_master, module_4_monthlques,
            module_6_pfmode, module_7_uploadattendance, module_8_runpayroll,
            module_9_download, module_10_aduittail, module_11_separation,
            new_hire_processing
        )
        register_module_routes(module_1_auth.app)
        from Modules.module_1_auth import init_db, ensure_default_users

        all_modules = [
            module_2_org, module_3_master, module_4_monthlques, module_6_pfmode,
            module_7_uploadattendance, module_8_runpayroll, module_9_download,
            module_10_aduittail, module_11_separation, new_hire_processing
        ]

        for mod in all_modules:
            if hasattr(mod, "app"):
                register_module_routes(mod.app)

        init_db()
        ensure_default_users()
        print("Application initialization complete. All modules registered.")

app._initialized = False


def ensure_app_initialized():
    if getattr(app, "_initialized", False):
        return
    initialize_app(app)
    app._initialized = True

ensure_app_initialized()


@app.teardown_appcontext
def teardown_db(error):
    try:
        close_db(error)
    except (NameError, AttributeError):
        pass


if __name__ == "__main__":
    print("\n=============================================")
    print("      PAYROLLPRO — PostgreSQL MODE           ")
    print("=============================================")
    print(f"  DB   : {os.getenv('DB_NAME','payrollpro')} @ {os.getenv('DB_HOST','localhost')}:{os.getenv('DB_PORT','5432')}")
    print(f"  URL  : http://127.0.0.1:5000")
    print("=============================================\n")
    app.run(debug=True, port=5000, host="0.0.0.0")
