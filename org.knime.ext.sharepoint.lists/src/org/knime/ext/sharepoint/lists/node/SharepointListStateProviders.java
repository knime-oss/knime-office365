/*
 * ------------------------------------------------------------------------
 *
 *  Copyright by KNIME AG, Zurich, Switzerland
 *  Website: http://www.knime.com; Email: contact@knime.com
 *
 *  This program is free software; you can redistribute it and/or modify
 *  it under the terms of the GNU General Public License, Version 3, as
 *  published by the Free Software Foundation.
 *
 *  This program is distributed in the hope that it will be useful, but
 *  WITHOUT ANY WARRANTY; without even the implied warranty of
 *  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
 *  GNU General Public License for more details.
 *
 *  You should have received a copy of the GNU General Public License
 *  along with this program; if not, see <http://www.gnu.org/licenses>.
 *
 *  Additional permission under GNU GPL version 3 section 7:
 *
 *  KNIME interoperates with ECLIPSE solely via ECLIPSE's plug-in APIs.
 *  Hence, KNIME and ECLIPSE are both independent programs and are not
 *  derived from each other. Should, however, the interpretation of the
 *  GNU GPL Version 3 ("License") under any applicable laws result in
 *  KNIME and ECLIPSE being a combined program, KNIME AG herewith grants
 *  you the additional permission to use and propagate KNIME together with
 *  ECLIPSE with only the license terms in place for ECLIPSE applying to
 *  ECLIPSE and the GNU GPL Version 3 applying for KNIME, provided the
 *  license terms of ECLIPSE themselves allow for the respective use and
 *  propagation of ECLIPSE together with KNIME.
 *
 *  Additional permission relating to nodes for KNIME that extend the Node
 *  Extension (and in particular that are based on subclasses of NodeModel,
 *  NodeDialog, and NodeView) and that only interoperate with KNIME through
 *  standard APIs ("Nodes"):
 *  Nodes are deemed to be separate and independent programs and to not be
 *  covered works.  Notwithstanding anything to the contrary in the
 *  License, the License does not apply to Nodes, you are not required to
 *  license Nodes under the License, and you are granted a license to
 *  prepare and propagate Nodes, in each case even if such Nodes are
 *  propagated with or for interoperation with KNIME.  The owner of a Node
 *  may freely choose the license terms applicable to such Node, including
 *  when such Node is propagated with or for interoperation with KNIME.
 * ---------------------------------------------------------------------
 *
 * History
 *   2026-03-31 (Jannik Löscher): created
 */
package org.knime.ext.sharepoint.lists.node;

import static org.knime.ext.sharepoint.lists.node.SharepointListParameters.DEBOUNCE_TIME;
import static org.knime.ext.sharepoint.lists.node.SharepointListParameters.DIALOG_CLIENT_TIMEOUT_MILLIS;
import static org.knime.ext.sharepoint.lists.node.SharepointListParameters.SYSLISTS_OPTION;

import java.io.IOException;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Comparator;
import java.util.List;
import java.util.Optional;
import java.util.concurrent.atomic.AtomicLong;
import java.util.concurrent.atomic.AtomicReference;
import java.util.function.Supplier;

import org.knime.core.node.InvalidSettingsException;
import org.knime.core.node.util.CheckUtils;
import org.knime.core.webui.node.dialog.defaultdialog.util.updates.StateComputationFailureException;
import org.knime.credentials.base.CredentialPortObjectSpec;
import org.knime.credentials.base.NoSuchCredentialException;
import org.knime.ext.sharepoint.GraphApiUtil;
import org.knime.ext.sharepoint.GraphCredentialUtil;
import org.knime.ext.sharepoint.lists.node.SharepointListParameters.CreateListParameters.NewListRef;
import org.knime.ext.sharepoint.lists.node.SharepointListParameters.ShowSystemLists.ShowSystemListsRef;
import org.knime.ext.sharepoint.parameters.DebouncedChoicesProvider;
import org.knime.ext.sharepoint.parameters.SharepointSiteParameters;
import org.knime.node.parameters.NodeParametersInput;
import org.knime.node.parameters.updates.StateProvider;
import org.knime.node.parameters.widget.choices.StringChoice;
import org.knime.node.parameters.widget.choices.StringChoicesProvider;

import com.microsoft.graph.http.GraphServiceException;
import com.microsoft.graph.options.Option;
import com.microsoft.graph.options.QueryOption;
import com.microsoft.graph.requests.GraphServiceClient;

import okhttp3.Request;

/**
 * Contains state providers for {@link SharepointListParameters}
 *
 * @author Jannik Löscher, KNIME GmbH, Konstanz, Germany
 */
@SuppressWarnings("restriction")
final class SharepointListStateProviders {

	private SharepointListStateProviders() {
		throw new UnsupportedOperationException("Utility class");
	}

    static final class ListNameChecker extends DebouncedChoicesProvider<String> implements StateProvider<String> {

        private static final AtomicReference<Thread> DEBOUNCE_LOCK = new AtomicReference<>();
        private static final AtomicLong LAST_TIME_CALLED = new AtomicLong();

        private Supplier<SharepointSiteParameters> m_siteParams;
        private Supplier<String> m_newName;

        ListNameChecker() {
            super(DEBOUNCE_TIME, DEBOUNCE_LOCK, LAST_TIME_CALLED);
        }

        @Override
        public void init(final StateProviderInitializer initializer) {
            initializer.computeAfterOpenDialog();
            m_siteParams = initializer.computeFromValueSupplier(SharepointSiteParameters.Ref.class);
            m_newName = initializer.computeFromValueSupplier(NewListRef.class);
        }

        @Override
        protected Optional<String> preDebounceCheck(final NodeParametersInput context) {
            final var value = m_newName.get();
            if (value.isEmpty()) {
                return Optional.of(""); // special won't check value as NotBlankValidation already present
            } else {
                return Optional.empty();
            }
        }

        @Override
        protected String computeStateDebounced(final NodeParametersInput context) {
            try {
                final var site = m_siteParams.get();
                final var client = createClient(context);
                final var siteId = site.getSiteId(client);

                final var page = client.sites(siteId).lists().buildRequest(getFilter(m_newName.get())) //
                        .get().getCurrentPage();

                CheckUtils.checkSetting(page.isEmpty() || page.stream().anyMatch(l -> l.system == null),
                        "Name cannot be used because a read-only system list with that name already exists.");
            } catch (InvalidSettingsException e) { // NOSONAR thrown by us
                return e.getMessage();
            } catch (IOException | IllegalStateException | GraphServiceException ignore) { // NOSONAR
                // do not spam dialog
            }
            return null;
        }

        private static List<Option> getFilter(final String name) {
            return List.of( //
                    new QueryOption("select", "system,displayName"), //
                    new QueryOption("filter", "displayName eq '%s'".formatted(name.replace("'", "''"))));
        }

        @Override
        protected String bounced() {
            return null;
        }
    }

    /**
     * Choices provider for SharePoint lists.
     */
    static sealed class ListChoicesProvider extends DebouncedChoicesProvider<List<StringChoice>>
            implements StringChoicesProvider {

        private static final AtomicReference<Thread> DEBOUNCE_LOCK = new AtomicReference<>();
        private static final AtomicLong LAST_TIME_CALLED = new AtomicLong();

        private Supplier<SharepointSiteParameters> m_siteParams;

        ListChoicesProvider() {
            super(DEBOUNCE_TIME, DEBOUNCE_LOCK, LAST_TIME_CALLED);
        }

        @Override
        public void init(final StateProviderInitializer initializer) {
            initializer.computeAfterOpenDialog();
            m_siteParams = initializer.computeFromValueSupplier(SharepointSiteParameters.Ref.class);
        }

        protected boolean showSystemLists() {
            return false;
        }

        @Override
        protected List<StringChoice> computeStateDebounced(final NodeParametersInput context) {
            try {
                final var site = m_siteParams.get();
                final var client = createClient(context);
                final var siteId = site.getSiteId(client);

                return listLists(client, siteId, showSystemLists());
            } catch (IOException | IllegalStateException | GraphServiceException ignored) { // NOSONAR
                // avoid log spam in dialog
                return List.of();
            }
        }

        @Override
        protected List<StringChoice> bounced() {
            return List.of();
        }

        private static List<StringChoice> listLists(final GraphServiceClient<Request> client, final String siteId,
                final boolean showSystemLists) {
            final var result = new ArrayList<StringChoice>();
            final var opt = showSystemLists ? SYSLISTS_OPTION : Collections.<Option>emptyList();

            var nextRequest = client.sites(siteId).lists();

            while (nextRequest != null) {
                final var resp = nextRequest.buildRequest(opt).get();
                for (final var list : resp.getCurrentPage()) {
                    final var displayText = list.displayName + " (" + list.name + ")"
                            + (list.system != null ? " (system)" : "");
                    final var id = String.join("\0", list.id, list.name, list.displayName);
                    result.add(new StringChoice(id, displayText));
                }
                nextRequest = resp.getNextPage();
            }

            result.sort(Comparator.comparing(StringChoice::text));
            return result;
        }
    }

    static final class ListWithSystemListsChoicesProvider extends ListChoicesProvider {
        private Supplier<Boolean> m_showSystemLists;

        @Override
        public void init(final StateProviderInitializer initializer) {
            m_showSystemLists = initializer.computeFromValueSupplier(ShowSystemListsRef.class);
            super.init(initializer);
        }

        @Override
        protected boolean showSystemLists() {
            return m_showSystemLists.get();
        }
    }

    static class SetTrueIfOpenedInDialog implements StateProvider<Boolean> {

        @Override
        public void init(final StateProviderInitializer initializer) {
            initializer.computeBeforeOpenDialog();

        }

        @Override
        public Boolean computeState(final NodeParametersInput parametersInput) throws StateComputationFailureException {
            return true;
        }

    }

    private static GraphServiceClient<Request> createClient(final NodeParametersInput context) throws IOException {
        final var credSpec = (CredentialPortObjectSpec) context.getInPortSpec(0)
                .orElseThrow(() -> new IOException("Credential port not connected"));

        try {
            final var authProvider = GraphCredentialUtil.createAuthenticationProvider(credSpec);
            return GraphApiUtil.createClient(authProvider, DIALOG_CLIENT_TIMEOUT_MILLIS, DIALOG_CLIENT_TIMEOUT_MILLIS);
        } catch (NoSuchCredentialException | IOException ex) {
            throw new IOException("Failed to create client: " + ex.getMessage(), ex);
        }
    }
}
