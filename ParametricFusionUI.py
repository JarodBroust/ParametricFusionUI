# ParametricFusionUI - panneau ancré de sliders "live" pour les paramètres utilisateur Fusion 360.
#
# Le panneau (palette HTML) reste ouvert sur le côté de la fenêtre. Chaque paramètre utilisateur
# y apparaît avec un slider et un champ de valeur ; le modèle se recalcule dès que la valeur change,
# sans ouvrir la boîte de dialogue "Modifier les paramètres".

import adsk.core
import adsk.fusion
import json
import os
import re
import sys
import threading
import time
import traceback

CMD_ID = 'PFUI_TogglePalette'
CMD_NAME = 'Paramètres live'
CMD_TOOLTIP = 'Affiche ou masque le panneau de sliders pour les paramètres utilisateur.'
NEW_CMD_ID = 'PFUI_NewParameter'
NEW_CMD_NAME = 'Nouveau paramètre'
NEW_CMD_TOOLTIP = ('Crée un paramètre utilisateur (nom, unité, valeur ou formule).\n'
                   'Astuce : menu « ⋮ » de cette commande > Modifier le raccourci clavier.')
EDIT_CMD_ID = 'PFUI_EditParameter'
EDIT_CMD_NAME = 'Modifier le paramètre'
EDIT_CMD_TOOLTIP = 'Modifie le nom, l\'unité, la valeur et le commentaire d\'un paramètre utilisateur.'
PALETTE_ID = 'PFUI_Palette'
PALETTE_NAME = 'Paramètres live'
PANEL_IDS = ['SolidModifyPanel', 'SolidScriptsAddinsPanel']
ATTR_GROUP = 'ParametricFusionUI'
STARTUP_EVENT_ID = 'PFUI_StartupTick'
OPEN_NEW_EVENT_ID = 'PFUI_OpenNewParameter'

_app = None
_ui = None
_handlers = []    # garde les handlers en vie (sinon le ramasse-miettes les supprime)
_app_events = []  # (événement, handler) au niveau application, retirés dans stop()

_HERE = os.path.dirname(os.path.abspath(__file__))
_NAME_RE = re.compile(r'^[A-Za-z_][A-Za-z0-9_]*$')
_NUMBER_EXPR = re.compile(r'^\s*[-+]?(\d+(\.\d*)?|\.\d+)([eE][-+]?\d+)?\s*[A-Za-z°"\' ]*\s*$')


# --------------------------------------------------------------------------- utilitaires design

def _design():
    """Design paramétrique du document actif, quel que soit l'espace de travail ouvert."""
    doc = _app.activeDocument
    if not doc:
        return None
    design = adsk.fusion.Design.cast(doc.products.itemByProductType('DesignProductType'))
    if not design or design.designType != adsk.fusion.DesignTypes.ParametricDesignType:
        return None
    return design


def _unit_factor(design, unit):
    """Valeur interne (cm, rad...) correspondant à 1 unité d'affichage."""
    if not unit:
        return 1.0
    try:
        f = design.unitsManager.evaluateExpression('1 ' + unit, unit)
        return f if f else 1.0
    except Exception:
        return 1.0


def _is_plain_number(expression):
    return bool(_NUMBER_EXPR.match(expression or ''))


def _fmt(v):
    return ('%.10g' % v).replace(',', '.')


def _load_cfg(design, name):
    attr = design.attributes.itemByName(ATTR_GROUP, name)
    if not attr:
        return None
    try:
        return json.loads(attr.value)
    except Exception:
        return None


def _param_info(design, p):
    unit = p.unit or ''
    return {
        'name': p.name,
        'unit': unit,
        'value': p.value / _unit_factor(design, unit),
        'expression': p.expression,
        'comment': p.comment,
        'favorite': bool(p.isFavorite),
        'driven': not _is_plain_number(p.expression),
        'cfg': _load_cfg(design, p.name),
    }


def _collect():
    design = _design()
    if not design:
        return {'ok': True, 'params': [], 'message': 'Aucun design paramétrique actif.'}
    params = [_param_info(design, design.userParameters.item(i))
              for i in range(design.userParameters.count)]
    return {'ok': True, 'params': params, 'document': _app.activeDocument.name,
            'defaultUnit': design.unitsManager.defaultLengthUnits}


# --------------------------------------------------------------------------- actions venant du HTML

def _set_value(data):
    design = _design()
    if not design:
        return {'ok': False, 'error': 'Aucun design paramétrique actif.'}
    p = design.userParameters.itemByName(data['name'])
    if not p:
        return {'ok': False, 'error': 'Paramètre introuvable : %s' % data['name']}
    expr = _fmt(float(data['value']))
    if p.unit:
        expr += ' ' + p.unit
    try:
        p.expression = expr
    except Exception:
        # Une sélection active peut bloquer la modification : on la vide et on réessaie.
        _ui.activeSelections.clear()
        p.expression = expr
    try:
        _app.activeViewport.refresh()
    except Exception:
        pass
    return {'ok': True, 'param': _param_info(design, p)}


def _save_cfg(data):
    design = _design()
    if not design:
        return {'ok': False, 'error': 'Aucun design paramétrique actif.'}
    name = data['name']
    if data.get('reset'):
        attr = design.attributes.itemByName(ATTR_GROUP, name)
        if attr:
            attr.deleteMe()
        return {'ok': True, 'cfg': None}
    cfg = {k: float(data[k]) for k in ('min', 'max', 'step')}
    design.attributes.add(ATTR_GROUP, name, json.dumps(cfg))
    return {'ok': True, 'cfg': cfg}


def _check_new(design, data, exclude=None):
    """Renvoie (message d'erreur ou None, expression normalisée).
    `exclude` : nom actuel du paramètre modifié (il peut garder son nom)."""
    if not design:
        return 'Aucun design paramétrique actif.', None
    name = (data.get('name') or '').strip()
    unit = (data.get('unit') or '').strip()
    expr = (data.get('expression') or '').strip()
    if not name:
        return 'Indique un nom.', None
    if not _NAME_RE.match(name):
        return 'Nom invalide : lettres, chiffres et _ uniquement, sans commencer par un chiffre.', None
    if name != exclude and design.allParameters.itemByName(name):
        return 'Un paramètre « %s » existe déjà.' % name, None
    if not expr:
        return 'Indique une valeur.', None
    if _is_plain_number(expr.replace(',', '.')):
        expr = expr.replace(',', '.')   # virgule décimale française : 12,5 -> 12.5
    if not design.unitsManager.isValidExpression(expr, unit):
        return 'Valeur « %s » invalide pour l\'unité « %s ».' % (expr, unit or 'aucune'), None
    return None, expr


def _create(data):
    design = _design()
    err, expr = _check_new(design, data)
    if err:
        return {'ok': False, 'error': err}
    name = data['name'].strip()
    p = design.userParameters.add(name, adsk.core.ValueInput.createByString(expr),
                                  (data.get('unit') or '').strip(), (data.get('comment') or '').strip())
    if data.get('favorite', _prefs['favOnly']):
        p.isFavorite = True   # sinon il serait masqué par le filtre « Favoris » du panneau
    res = _collect()
    res['created'] = name
    return res


_prefs = {'favOnly': False}


def _ready(data):
    if 'favOnly' in data:
        _prefs['favOnly'] = bool(data['favOnly'])
    return _collect()


def _delete(data):
    design = _design()
    if not design:
        return {'ok': False, 'error': 'Aucun design paramétrique actif.'}
    name = data.get('name', '')
    p = design.userParameters.itemByName(name)
    if not p:
        return {'ok': False, 'error': 'Paramètre introuvable : %s' % name}
    try:
        deps = p.dependentParameters
        if deps and deps.count:
            names = [deps.item(i).name for i in range(min(deps.count, 6))]
            more = ' …' if deps.count > 6 else ''
            return {'ok': False, 'error': 'Impossible de supprimer « %s » : utilisé par %s%s. '
                    'Remplace d\'abord ces références par une valeur.' % (name, ', '.join(names), more)}
    except Exception:
        pass
    try:
        if not p.deleteMe():
            return {'ok': False, 'error': 'Fusion a refusé la suppression (paramètre encore utilisé ?).'}
    except Exception as e:
        return {'ok': False, 'error': 'Suppression impossible : %s' % e}
    attr = design.attributes.itemByName(ATTR_GROUP, name)
    if attr:
        attr.deleteMe()
    return _collect()


def _dependents(p):
    try:
        deps = p.dependentParameters
        return [deps.item(i).name for i in range(deps.count)] if deps else []
    except Exception:
        return []


def _edit(target, data):
    """Applique nom / unité / valeur / commentaire au paramètre `target`."""
    design = _design()
    if not design:
        return {'ok': False, 'error': 'Aucun design paramétrique actif.'}
    p = design.userParameters.itemByName(target)
    if not p:
        return {'ok': False, 'error': 'Paramètre introuvable : %s' % target}
    err, expr = _check_new(design, data, exclude=target)
    if err:
        return {'ok': False, 'error': err}
    name = data['name'].strip()
    unit = (data.get('unit') or '').strip()
    comment = (data.get('comment') or '').strip()
    unit_changed = unit != (p.unit or '')

    # 1) unité et commentaire : modification directe si l'API l'accepte...
    failed = []
    if unit_changed:
        try:
            p.unit = unit
        except Exception:
            failed.append('l\'unité')
    if comment != (p.comment or ''):
        try:
            p.comment = comment
        except Exception:
            failed.append('le commentaire')

    # ... sinon recréation du paramètre, possible seulement s'il n'est utilisé nulle part
    if failed:
        deps = _dependents(p)
        if deps:
            more = ' …' if len(deps) > 6 else ''
            return {'ok': False, 'error': 'Fusion ne permet pas de changer %s d\'un paramètre utilisé '
                    '(par %s%s). Modifie le nom ou la valeur, ou supprime d\'abord ces références.'
                    % (' et '.join(failed), ', '.join(deps[:6]), more)}
        fav = bool(p.isFavorite)
        cfg_attr = design.attributes.itemByName(ATTR_GROUP, target)
        cfg_value = cfg_attr.value if cfg_attr else None
        if not p.deleteMe():
            return {'ok': False, 'error': 'Fusion a refusé de recréer le paramètre.'}
        if cfg_attr:
            cfg_attr.deleteMe()
        p = design.userParameters.add(name, adsk.core.ValueInput.createByString(expr), unit, comment)
        p.isFavorite = fav
        if cfg_value and not unit_changed:
            design.attributes.add(ATTR_GROUP, name, cfg_value)
    else:
        # 2) valeur, puis renommage (Fusion met à jour les cotes et formules qui l'utilisent)
        if p.expression != expr:
            p.expression = expr
        if name != target:
            p.name = name
        cfg_attr = design.attributes.itemByName(ATTR_GROUP, target)
        if cfg_attr:
            value = cfg_attr.value
            cfg_attr.deleteMe()
            if not unit_changed:       # la plage du slider n'a plus de sens dans une autre unité
                design.attributes.add(ATTR_GROUP, name, value)

    res = _collect()
    res['created'] = name
    return res


def _convert_expr(design, p, new_unit):
    """Expression proposée quand l'unité change : même grandeur si les unités sont compatibles
    (50 mm -> 5 cm), sinon même nombre. Les formules sont laissées telles quelles."""
    expr = p.expression
    if not _is_plain_number(expr):
        return expr
    old = p.unit or ''
    um = design.unitsManager
    try:
        compatible = bool(old) and bool(new_unit) and um.isValidExpression('1 ' + old, new_unit)
    except Exception:
        compatible = False
    v = p.value / _unit_factor(design, new_unit if compatible else old)
    return _fmt(round(v, 10)) + (' ' + new_unit if new_unit else '')


def _request_new_dialog(data):
    _app.fireCustomEvent(OPEN_NEW_EVENT_ID, '')
    return {'ok': True}


def _request_edit_dialog(data):
    _app.fireCustomEvent(OPEN_NEW_EVENT_ID, data.get('name') or '')
    return {'ok': True}


_ACTIONS = {
    'newParam': _request_new_dialog,
    'editParam': _request_edit_dialog,
    'delete': _delete,
    'ready': _ready,
    'refresh': _ready,
    'create': _create,
    'set': _set_value,
    'saveCfg': _save_cfg,
}


# --------------------------------------------------------------------------- palette
# Juste après le démarrage, Fusion peut créer la palette alors que la zone d'interface qui
# doit l'accueillir n'existe pas encore : tout accès à la palette lève alors
# « InternalValidationError : pArea ». Toutes les opérations sont donc protégées et une
# palette inutilisable est supprimée pour être recréée plus tard.

_dock_state = {'pending': False}


def _palette():
    try:
        return _ui.palettes.itemById(PALETTE_ID)
    except Exception:
        return None


def _palette_ok(pal):
    try:
        pal.isVisible
        return True
    except Exception:
        return False


def _is_visible(pal):
    try:
        return bool(pal and pal.isVisible)
    except Exception:
        return False


def _push_refresh():
    pal = _palette()
    if _is_visible(pal):
        try:
            pal.sendInfoToHTML('params', json.dumps(_collect()))
        except Exception:
            pass


def _ui_ready():
    """Vrai quand Fusion a fini de démarrer et affiche un espace de travail."""
    try:
        if not bool(_app.isStartupComplete):
            return False
    except Exception:
        pass
    try:
        return _ui.activeWorkspace is not None
    except Exception:
        return False


def _ensure_palette(visible=True):
    """Crée (ou réaffiche) la palette. Renvoie None si Fusion n'est pas encore prêt."""
    pal = _palette()
    if pal and not _palette_ok(pal):
        try:
            pal.deleteMe()
        except Exception:
            pass
        pal = None
    if not pal:
        html = os.path.join(_HERE, 'palette', 'index.html').replace('\\', '/')
        pal = _ui.palettes.add(PALETTE_ID, PALETTE_NAME, html, visible, True, True, 320, 600, True)
        if not _palette_ok(pal):
            try:
                pal.deleteMe()
            except Exception:
                pass
            return None
        _dock_state['pending'] = True
        h = _HTMLHandler()
        pal.incomingFromHTML.add(h)
        _handlers.append(h)
    else:
        try:
            pal.isVisible = visible
        except Exception:
            return None
    _try_dock(pal)
    return pal


def _try_dock(pal=None):
    """Ancre la palette à droite ; renvoie False si Fusion refuse encore (on réessaiera)."""
    if not _dock_state['pending']:
        return True
    pal = pal or _palette()
    if not _is_visible(pal):
        return False
    try:
        pal.dockingState = adsk.core.PaletteDockingStates.PaletteDockStateRight
        _dock_state['pending'] = False
        return True
    except Exception:
        return False


def _show_when_possible():
    """Tente d'afficher et d'ancrer la palette ; renvoie True quand c'est fait."""
    if not _ui_ready():
        return False
    pal = _palette()
    if not pal or not _palette_ok(pal):
        pal = _ensure_palette(True)
        if not pal:
            return False
        _push_refresh()
    return _try_dock(pal)


# --------------------------------------------------------------------------- handlers

class _HTMLHandler(adsk.core.HTMLEventHandler):
    def notify(self, args):
        a = adsk.core.HTMLEventArgs.cast(args)
        try:
            fn = _ACTIONS.get(a.action)
            if not fn:
                return
            data = json.loads(a.data) if a.data else {}
            a.returnData = json.dumps(fn(data))
        except Exception:
            a.returnData = json.dumps({'ok': False, 'error': traceback.format_exc(limit=3)})


class _CmdCreated(adsk.core.CommandCreatedEventHandler):
    def notify(self, args):
        try:
            cmd = adsk.core.CommandCreatedEventArgs.cast(args).command
            cmd.isRepeatable = False
            h = _CmdExecute()
            cmd.execute.add(h)
            _handlers.append(h)
        except Exception:
            _ui.messageBox(traceback.format_exc())


class _CmdExecute(adsk.core.CommandEventHandler):
    def notify(self, args):
        try:
            pal = _palette()
            _ensure_palette(not _is_visible(pal))
            _push_refresh()
        except Exception:
            _ui.messageBox(traceback.format_exc())


UNIT_CHOICES = [('mm', 'mm'), ('cm', 'cm'), ('m', 'm'), ('in', 'in'),
                ('deg', 'deg (angle)'), ('', 'Aucune unité')]

# État de la boîte ouverte : 'new' ou 'edit', paramètre ciblé, choix d'unités affichés, et
# dernière expression proposée automatiquement lors d'un changement d'unité.
_dialog = {'mode': 'new', 'target': None, 'choices': [], 'auto_expr': None}


def _unit_choices(extra=None):
    choices = list(UNIT_CHOICES)
    design = _design()
    known = [u for u, _ in choices]
    for u in (design.unitsManager.defaultLengthUnits if design else None, extra):
        if u and u not in known:
            choices.insert(0, (u, u))
            known.append(u)
    return choices


def _read_new_inputs(inputs):
    dd = adsk.core.DropDownCommandInput.cast(inputs.itemById('pfui_unit'))
    label = dd.selectedItem.name if dd.selectedItem else ''
    unit = next((u for u, l in _dialog['choices'] if l == label), '')
    return {
        'name': adsk.core.StringValueCommandInput.cast(inputs.itemById('pfui_name')).value,
        'unit': unit,
        'expression': adsk.core.StringValueCommandInput.cast(inputs.itemById('pfui_expr')).value,
        'comment': adsk.core.StringValueCommandInput.cast(inputs.itemById('pfui_comment')).value,
    }


def _focus_first_field_later(delay=0.15):
    """L'API Fusion ne permet pas de donner le focus à un champ : sous Windows, on simule
    une tabulation (qui place le curseur dans le premier champ de la boîte de commande),
    une fois les touches de modification relâchées et seulement si Fusion est au premier plan."""
    if sys.platform != 'win32':
        return

    def go():
        try:
            import ctypes
            u = ctypes.windll.user32
            modifiers = (0x10, 0x11, 0x12, 0x5B, 0x5C)  # Maj, Ctrl, Alt, Win gauche/droite
            for _ in range(40):                          # jusqu'à 2 s pour relâcher le raccourci
                if not any(u.GetAsyncKeyState(k) & 0x8000 for k in modifiers):
                    break
                time.sleep(0.05)
            else:
                return
            pid = ctypes.c_ulong()
            u.GetWindowThreadProcessId(u.GetForegroundWindow(), ctypes.byref(pid))
            if pid.value != os.getpid():
                return
            u.keybd_event(0x09, 0, 0, 0)   # Tab enfoncée
            u.keybd_event(0x09, 0, 2, 0)   # Tab relâchée
        except Exception:
            pass

    threading.Timer(delay, go).start()


class _NewCmdActivate(adsk.core.CommandEventHandler):
    def notify(self, args):
        _focus_first_field_later()


class _OpenDialogRequested(adsk.core.CustomEventHandler):
    """additionalInfo vide -> création ; sinon nom du paramètre à modifier."""
    def notify(self, args):
        try:
            target = adsk.core.CustomEventArgs.cast(args).additionalInfo or ''
            if target:
                _dialog['target'] = target
                _ui.commandDefinitions.itemById(EDIT_CMD_ID).execute()
            else:
                _ui.commandDefinitions.itemById(NEW_CMD_ID).execute()
        except Exception:
            _ui.messageBox(traceback.format_exc())


class _ParamDialogCreated(adsk.core.CommandCreatedEventHandler):
    """Boîte de commande Fusion (création ou modification) : elle reçoit le focus clavier,
    contrairement à la palette HTML."""
    def __init__(self, mode):
        super().__init__()
        self.mode = mode

    def notify(self, args):
        try:
            cmd = adsk.core.CommandCreatedEventArgs.cast(args).command
            cmd.isRepeatable = False
            design = _design()
            p = None
            if self.mode == 'edit':
                p = design.userParameters.itemByName(_dialog['target'] or '') if design else None
                if not p:
                    _ui.messageBox('Paramètre introuvable : %s' % _dialog['target'])
                    return
            _dialog['mode'] = self.mode
            _dialog['target'] = p.name if p else None
            cmd.okButtonText = 'Enregistrer' if p else 'Créer'

            unit = (p.unit or '') if p else (design.unitsManager.defaultLengthUnits if design else 'mm')
            _dialog['choices'] = _unit_choices(unit)
            _dialog['auto_expr'] = p.expression if p else None

            inputs = cmd.commandInputs
            inputs.addStringValueInput('pfui_name', 'Nom', p.name if p else '')
            dd = inputs.addDropDownCommandInput('pfui_unit', 'Unité',
                                                adsk.core.DropDownStyles.TextListDropDownStyle)
            for u, label in _dialog['choices']:
                dd.listItems.add(label, u == unit, '')
            inputs.addStringValueInput('pfui_expr', 'Valeur ou formule', p.expression if p else '')
            inputs.addStringValueInput('pfui_comment', 'Commentaire', (p.comment or '') if p else '')
            msg = inputs.addTextBoxCommandInput('pfui_msg', '', '', 2, True)
            msg.isFullWidth = True
            for event, cls in ((cmd.execute, _NewCmdExecute),
                               (cmd.activate, _NewCmdActivate),
                               (cmd.validateInputs, _NewCmdValidate),
                               (cmd.inputChanged, _NewCmdInputChanged)):
                h = cls()
                event.add(h)
                _handlers.append(h)
        except Exception:
            _ui.messageBox(traceback.format_exc())


def _dialog_check(data):
    exclude = _dialog['target'] if _dialog['mode'] == 'edit' else None
    return _check_new(_design(), data, exclude=exclude)


class _NewCmdValidate(adsk.core.ValidateInputsEventHandler):
    def notify(self, args):
        try:
            a = adsk.core.ValidateInputsEventArgs.cast(args)
            err, _ = _dialog_check(_read_new_inputs(a.inputs))
            a.areInputsValid = err is None
        except Exception:
            pass


class _NewCmdInputChanged(adsk.core.InputChangedEventHandler):
    def notify(self, args):
        try:
            a = adsk.core.InputChangedEventArgs.cast(args)
            # modification : changer l'unité convertit la valeur (si l'utilisateur ne l'a pas retouchée)
            if _dialog['mode'] == 'edit' and a.input.id == 'pfui_unit':
                design = _design()
                p = design.userParameters.itemByName(_dialog['target']) if design else None
                expr_in = adsk.core.StringValueCommandInput.cast(a.inputs.itemById('pfui_expr'))
                if p and expr_in.value == _dialog['auto_expr']:
                    new_expr = _convert_expr(design, p, _read_new_inputs(a.inputs)['unit'])
                    expr_in.value = new_expr
                    _dialog['auto_expr'] = new_expr
            data = _read_new_inputs(a.inputs)
            err, _ = _dialog_check(data)
            if not data['name'].strip() or (not data['expression'].strip() and err == 'Indique une valeur.'):
                err = None  # pas de message tant que l'utilisateur n'a pas fini de remplir
            box = adsk.core.TextBoxCommandInput.cast(a.inputs.itemById('pfui_msg'))
            box.formattedText = '<span style="color:#d23f31">%s</span>' % err if err else ''
        except Exception:
            pass


class _NewCmdExecute(adsk.core.CommandEventHandler):
    def notify(self, args):
        try:
            cmd = adsk.core.CommandEventArgs.cast(args).command
            data = _read_new_inputs(cmd.commandInputs)
            if _dialog['mode'] == 'edit':
                res = _edit(_dialog['target'], data)
            else:
                res = _create(data)
            if not res.get('ok'):
                args.executeFailed = True   # annule les éventuels changements partiels
                _ui.messageBox(res.get('error') or 'Échec.')
                return
            pal = _ensure_palette(True)
            if pal:
                pal.sendInfoToHTML('params', json.dumps(res))
        except Exception:
            _ui.messageBox(traceback.format_exc())


class _DocActivated(adsk.core.DocumentEventHandler):
    def notify(self, args):
        try:
            if _startup_pending():      # filet de sécurité si l'attente au démarrage n'a pas abouti
                if _show_when_possible():
                    _startup_stop.set()
            else:
                _try_dock()
        except Exception:
            pass
        _push_refresh()


class _WorkspaceActivated(adsk.core.WorkspaceEventHandler):
    def notify(self, args):
        try:
            if _startup_pending() and _show_when_possible():
                _startup_stop.set()
        except Exception:
            pass


# --------------------------------------------------------------------------- attente fin de démarrage
# Au lancement de Fusion, l'add-in démarre avant que l'interface soit prête : une palette créée
# à ce moment-là reste invisible. Un thread envoie donc un "tick" toutes les 0,5 s (via un
# événement personnalisé, traité sur le thread principal) jusqu'à ce que Fusion ait fini de démarrer.

_startup_stop = threading.Event()
_startup_ticks_after_ready = 0


def _startup_complete():
    try:
        return bool(_app.isStartupComplete)
    except Exception:
        return True  # anciennes versions sans cette propriété : on se fie au délai


def _startup_pending():
    return _startup_mode['on'] and not _startup_stop.is_set()


_startup_mode = {'on': False}


class _StartupTick(adsk.core.CustomEventHandler):
    def notify(self, args):
        global _startup_ticks_after_ready
        if _startup_stop.is_set() or not _ui_ready():
            return
        _startup_ticks_after_ready += 1
        if _startup_ticks_after_ready < 3:   # ~1 s de marge une fois l'UI prête
            return
        try:
            if _show_when_possible():
                _startup_stop.set()
        except Exception:
            pass  # on réessaiera au tick suivant (ou à l'activation d'un document)


def _startup_waiter():
    for _ in range(240):  # 2 minutes maximum
        if _startup_stop.wait(0.5):
            return
        try:
            _app.fireCustomEvent(STARTUP_EVENT_ID, '')
        except Exception:
            return


def _wait_for_startup():
    global _startup_ticks_after_ready
    _startup_ticks_after_ready = 0
    ev = _app.registerCustomEvent(STARTUP_EVENT_ID)
    h = _StartupTick()
    ev.add(h)
    _handlers.append(h)
    _startup_stop.clear()
    _startup_mode['on'] = True
    threading.Thread(target=_startup_waiter, daemon=True).start()


class _CmdTerminated(adsk.core.ApplicationCommandEventHandler):
    """Resynchronise le panneau après une commande (Modifier les paramètres, Annuler, etc.)."""
    def notify(self, args):
        try:
            a = adsk.core.ApplicationCommandEventArgs.cast(args)
            if a.commandId in ('SelectCommand', CMD_ID, NEW_CMD_ID, EDIT_CMD_ID):
                return
            _push_refresh()
        except Exception:
            pass


# --------------------------------------------------------------------------- cycle de vie

def run(context):
    global _app, _ui
    try:
        _app = adsk.core.Application.get()
        _ui = _app.userInterface

        commands = [
            (CMD_ID, CMD_NAME, CMD_TOOLTIP, 'resources', _CmdCreated, True),
            (NEW_CMD_ID, NEW_CMD_NAME, NEW_CMD_TOOLTIP, 'resources_new', 'new', False),
        ]
        for cid, name, tip, res_dir, handler, promote in commands:
            cmd_def = _ui.commandDefinitions.itemById(cid)
            if not cmd_def:
                res = os.path.join(_HERE, res_dir)
                cmd_def = _ui.commandDefinitions.addButtonDefinition(
                    cid, name, tip, res if os.path.isdir(res) else '')
            h = _ParamDialogCreated(handler) if isinstance(handler, str) else handler()
            cmd_def.commandCreated.add(h)
            _handlers.append(h)
            for panel_id in PANEL_IDS:
                panel = _ui.allToolbarPanels.itemById(panel_id)
                if panel and not panel.controls.itemById(cid):
                    ctrl = panel.controls.addCommand(cmd_def)
                    if promote and panel_id == PANEL_IDS[0]:
                        ctrl.isPromoted = True

        h = _DocActivated()
        _app.documentActivated.add(h)
        _app_events.append((_app.documentActivated, h))
        h = _CmdTerminated()
        _ui.commandTerminated.add(h)
        _app_events.append((_ui.commandTerminated, h))
        h = _WorkspaceActivated()
        _ui.workspaceActivated.add(h)
        _app_events.append((_ui.workspaceActivated, h))
        # « Modifier le paramètre » : commande sans bouton, ouverte depuis le panneau (✎)
        edit_def = _ui.commandDefinitions.itemById(EDIT_CMD_ID)
        if not edit_def:
            res = os.path.join(_HERE, 'resources_new')
            edit_def = _ui.commandDefinitions.addButtonDefinition(
                EDIT_CMD_ID, EDIT_CMD_NAME, EDIT_CMD_TOOLTIP, res if os.path.isdir(res) else '')
        h = _ParamDialogCreated('edit')
        edit_def.commandCreated.add(h)
        _handlers.append(h)

        ev = _app.registerCustomEvent(OPEN_NEW_EVENT_ID)
        h = _OpenDialogRequested()
        ev.add(h)
        _handlers.append(h)

        is_startup = False
        try:
            is_startup = bool(context.get('IsApplicationStartup', False))
        except Exception:
            pass
        if is_startup:
            _wait_for_startup()  # le panneau sera créé une fois l'interface de Fusion prête
        else:
            _ensure_palette(True)
    except Exception:
        if _ui:
            _ui.messageBox('ParametricFusionUI - erreur au démarrage :\n' + traceback.format_exc())


def stop(context):
    try:
        _startup_stop.set()
        for event_id in (STARTUP_EVENT_ID, OPEN_NEW_EVENT_ID):
            try:
                _app.unregisterCustomEvent(event_id)
            except Exception:
                pass
        pal = _palette()
        if pal:
            pal.deleteMe()
        for cid in (CMD_ID, NEW_CMD_ID, EDIT_CMD_ID):
            for panel_id in PANEL_IDS:
                panel = _ui.allToolbarPanels.itemById(panel_id)
                ctrl = panel.controls.itemById(cid) if panel else None
                if ctrl:
                    ctrl.deleteMe()
            cmd_def = _ui.commandDefinitions.itemById(cid)
            if cmd_def:
                cmd_def.deleteMe()
        for event, h in _app_events:
            event.remove(h)
        _app_events.clear()
        _handlers.clear()
    except Exception:
        if _ui:
            _ui.messageBox('ParametricFusionUI - erreur à l\'arrêt :\n' + traceback.format_exc())
