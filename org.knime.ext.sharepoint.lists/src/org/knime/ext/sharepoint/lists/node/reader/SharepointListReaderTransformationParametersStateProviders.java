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
 */
package org.knime.ext.sharepoint.lists.node.reader;

import java.io.IOException;
import java.util.Collection;
import java.util.List;
import java.util.concurrent.atomic.AtomicLong;
import java.util.concurrent.atomic.AtomicReference;
import java.util.function.Supplier;

import org.knime.base.node.io.filehandling.webui.reader2.ColumnSpecSettings;
import org.knime.base.node.io.filehandling.webui.reader2.DataTypeSerializer;
import org.knime.base.node.io.filehandling.webui.reader2.TableSpecSettings;
import org.knime.base.node.io.filehandling.webui.reader2.TransformationElementSettings;
import org.knime.base.node.io.filehandling.webui.reader2.TransformationParametersStateProvidersCommon;
import org.knime.base.node.io.filehandling.webui.reader2.TransformationParametersStateProvidersCommon.TableSpecSettingsRef;
import org.knime.base.node.io.filehandling.webui.reader2.TransformationParametersStateProvidersCommon.TransformationElementSettingsRef;
import org.knime.core.data.DataType;
import org.knime.core.node.NodeLogger;
import org.knime.credentials.base.CredentialPortObjectSpec;
import org.knime.credentials.base.NoSuchCredentialException;
import org.knime.ext.sharepoint.GraphApiUtil;
import org.knime.ext.sharepoint.GraphCredentialUtil;
import org.knime.ext.sharepoint.lists.node.SharepointListParameters;
import org.knime.ext.sharepoint.lists.node.reader.SharepointListReaderNodeParameters.SharepointListReaderParametersRef;
import org.knime.ext.sharepoint.lists.node.reader.framework.SharepointListReader;
import org.knime.ext.sharepoint.lists.node.reader.framework.SharepointListReadingClient;
import org.knime.ext.sharepoint.parameters.DebouncedChoicesProvider;
import org.knime.ext.sharepoint.parameters.SharepointSiteParameters;
import org.knime.filehandling.core.node.table.reader.selector.ColumnFilterMode;
import org.knime.filehandling.core.node.table.reader.spec.TypedReaderTableSpec;
import org.knime.node.parameters.NodeParametersInput;
import org.knime.node.parameters.updates.StateComputationAbortException;
import org.knime.node.parameters.updates.StateProvider;
import org.knime.node.parameters.widget.choices.StringChoice;
import org.knime.node.parameters.widget.choices.StringChoicesProvider;

/**
 * @author Thomas Reifenberger, TNG Technology Consulting GmbH, Germany
 */
final class SharepointListReaderTransformationParametersStateProviders {

    private static final NodeLogger LOGGER =
        NodeLogger.getLogger(SharepointListReaderTransformationParametersStateProviders.class);

    private static final long DEBOUNCE_TIME = 1500;

    record TypedReaderTableSpecWithKey(String sourceId, TypedReaderTableSpec<DataType> spec)
        implements TransformationParametersStateProvidersCommon.HasTableSpec<DataType> {
        @Override
        public TypedReaderTableSpec<DataType> getTableSpec() {
            return spec;
        }
    }

        static final class TypedReaderTableSpecsProvider
            extends DebouncedChoicesProvider<Collection<TypedReaderTableSpecWithKey>>
            implements StateProvider<Collection<TypedReaderTableSpecWithKey>> {

        private static final AtomicReference<Thread> DEBOUNCE_LOCK = new AtomicReference<>();
        private static final AtomicLong LAST_TIME_CALLED = new AtomicLong();

        private Supplier<SharepointListReaderParameters> m_readerNodeParamsSupplier;

        TypedReaderTableSpecsProvider() {
            super(DEBOUNCE_TIME, DEBOUNCE_LOCK, LAST_TIME_CALLED);
        }

        @Override
        public void init(final StateProviderInitializer initializer) {
            initializer.computeAfterOpenDialog();
            m_readerNodeParamsSupplier = initializer.getValueSupplier(SharepointListReaderParametersRef.class);
        }

        @Override
        public Collection<TypedReaderTableSpecWithKey> computeStateDebounced(
                final NodeParametersInput parametersInput) {
            var config = new SharepointListReaderMultiTableReadConfig();
            var readerParams = m_readerNodeParamsSupplier.get();
            readerParams.saveToConfig(config);
            var listParams = config.getReaderSpecificConfig().getListParameters();
            final var credSpec = (CredentialPortObjectSpec)parametersInput.getInPortSpecs()[0];

            if ((listParams.getExistingListId() == null && listParams.getExistingListInternalName() == null
                    && listParams.getExistingListDisplayName() == null) || credSpec == null || !credSpec.isPresent()) {
                // if no list is selected or credentials are absent, we cannot compute any specs, but this is not an
                // error
                return List.of();
            }

            try {
                var client = createClient(credSpec, //
                    m_readerNodeParamsSupplier.get().m_timeout.getConnectionTimeoutMillis(), //
                    m_readerNodeParamsSupplier.get().m_timeout.getReadTimeoutMillis());
                var tableReader = new SharepointListReader();
                var spec = tableReader.readSpec(client, config.getTableReadConfig(), null);
                return List.of(new TypedReaderTableSpecWithKey("0", spec));
            } catch (Exception e) { // NOSONAR intentionally catching all exceptions to prevent stale UI state providers
                // TODO NOSONAR Implement error at widget
                LOGGER.info("Could not compute table specs", e);
                return List.of();
            }
        }

        /**
         * package-private for testing
         */
        static SharepointListReadingClient createClient(final CredentialPortObjectSpec credSpec,
            final int connectionTimeoutMillis, final int readTimeoutMillis) throws StateComputationAbortException {
            try {
                final var graphClient =
                    GraphApiUtil.createClient(GraphCredentialUtil.createAuthenticationProvider(credSpec),
                        connectionTimeoutMillis, readTimeoutMillis);
                return new SharepointListReadingClient(graphClient);
            } catch (NoSuchCredentialException | IOException e) {
                // TODO NOSONAR Implement error at widget
                LOGGER.info("Could not create Graph client", e);
                throw new StateComputationAbortException();
            }
        }

        @Override
        protected List<TypedReaderTableSpecWithKey> bounced() {
            return List.of();
        }

        interface Dependent {
            default Class<TypedReaderTableSpecsProvider> getTypedReaderTableSpecsProvider() {
                return TypedReaderTableSpecsProvider.class;
            }

            /**
             * List all triggers here (using initializer.computeOnValueChange(...)) that should lead to a recomputation
             * of the table specs. I.e. the fields referenced here should be a subset of the dependencies of
             * {@link TypedReaderTableSpecsProvider#computeState(NodeParametersInput)}.
             *
             * @param initializer the initializer
             */
            default void initConfigIdTriggers(final StateProviderInitializer initializer) {
                initializer.computeOnValueChange(SharepointSiteParameters.Ref.class);
                initializer.computeOnValueChange(SharepointListParameters.ExistingListRef.class);
            }
        }
    }

    abstract static class DependsOnTypedReaderTableSpecProvider<P>
        implements StateProvider<P>, TypedReaderTableSpecsProvider.Dependent, DataTypeSerializer {

        protected Supplier<Collection<TypedReaderTableSpecWithKey>> m_specSupplier;

        @Override
        public void init(final StateProviderInitializer initializer) {
            initTriggers(initializer);
            m_specSupplier = initializer.computeFromProvidedState(getTypedReaderTableSpecsProvider());
        }

        private void initTriggers(final StateProviderInitializer initializer) {
            initializer.computeAfterOpenDialog();
            initConfigIdTriggers(initializer);
        }
    }

    static final class TableSpecSettingsProvider extends DependsOnTypedReaderTableSpecProvider<TableSpecSettings[]> {

        @Override
        public TableSpecSettings[] computeState(final NodeParametersInput context) {
            final var suppliedSpecs = m_specSupplier.get();
            if (suppliedSpecs == null) {
                return null; // NOSONAR we deliberately return null here to indicate that no computation is
                             // possible
            }

            return suppliedSpecs.stream()
                .map(e -> new TableSpecSettings(e.sourceId(),
                    e.spec().stream().map(spec -> new ColumnSpecSettings(spec.getName().get(),
                        toSerializableType(spec.getType()), spec.hasType())).toArray(ColumnSpecSettings[]::new)))
                .toArray(TableSpecSettings[]::new);
        }
    }

    static final class TransformationElementSettingsProvider
        extends DependsOnTypedReaderTableSpecProvider<TransformationElementSettings[]>
        implements SharepointListReaderSpecific.ProductionPathProviderAndTypeHierarchy,
        TransformationParametersStateProvidersCommon.TransformationElementsMapper<DataType> {

        private Supplier<TransformationElementSettings[]> m_existingSettings;

        private Supplier<TableSpecSettings[]> m_existingSpecs;

        @Override
        public void init(final StateProviderInitializer initializer) {
            super.init(initializer);
            m_existingSettings = initializer.getValueSupplier(TransformationElementSettingsRef.class);
            m_existingSpecs = initializer.getValueSupplier(TableSpecSettingsRef.class);
        }

        @Override
        public TransformationElementSettings[] computeState(final NodeParametersInput parametersInput) {
            final var suppliedSpecs = m_specSupplier.get();
            final var existingSpecs = m_existingSpecs.get();
            return toTransformationElements(suppliedSpecs == null ? List.of() : suppliedSpecs, //
                ColumnFilterMode.UNION, // we only have one input table / list, so the filter mode does not matter
                m_existingSettings.get(), getExistingSpecsUnion(this, existingSpecs));
        }
    }

    static final class TypeChoicesProvider implements StringChoicesProvider,
        SharepointListReaderSpecific.ProductionPathProviderAndTypeHierarchy, TypedReaderTableSpecsProvider.Dependent,
        TransformationParametersStateProvidersCommon.TypeChoicesMapper<DataType> {

        private Supplier<String> m_columnNameSupplier;

        private Supplier<? extends Collection<? extends TransformationParametersStateProvidersCommon //
                .HasTableSpec<DataType>>> m_specSupplier;

        @Override
        public void init(final StateProviderInitializer initializer) {
            m_columnNameSupplier = initializer.getValueSupplier(TransformationElementSettings.ColumnNameRef.class);
            initializer.computeOnValueChange(TableSpecSettingsRef.class);
            m_specSupplier = initializer.computeFromProvidedState(getTypedReaderTableSpecsProvider());
        }

        @Override
        public List<StringChoice> computeState(final NodeParametersInput context) {
            final var columnName = m_columnNameSupplier.get();
            final var suppliedSpecs = m_specSupplier.get();
            final List<TypedReaderTableSpec<DataType>> specsOnly = suppliedSpecs == null ? List.of() : suppliedSpecs
                .stream().map(TransformationParametersStateProvidersCommon.HasTableSpec::getTableSpec).toList();
            return computeTypeChoices(specsOnly, columnName);
        }

    }

    static final class TransformationSettingsWidgetModification extends TransformationParametersStateProvidersCommon //
            .AbstractTransformationSettingsWidgetModification<TableSpecSettings> {

        @Override
        protected Class<TableSpecSettingsProvider> getSpecsValueProvider() {
            return TableSpecSettingsProvider.class;
        }

        @Override
        protected Class<TypeChoicesProvider> getTypeChoicesProvider() {
            return TypeChoicesProvider.class;
        }

        @Override
        protected Class<TransformationElementSettingsProvider> getTransformationSettingsValueProvider() {
            return TransformationElementSettingsProvider.class;
        }

    }

    private SharepointListReaderTransformationParametersStateProviders() {
        // Not intended to be initialized
    }

}
